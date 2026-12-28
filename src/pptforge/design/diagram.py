"""AESTH-011 确定性架构/流程图组件：纯数据 DiagramSpec → 布局 / HTML / SVG。

严格校验节点/边/分组/层级，输出原生可映射的框/正交边/文本；无 LLM/网络/浏览器。
"""

from __future__ import annotations

import html as _html
import math
import re
import unicodedata
from collections.abc import Mapping, Sequence
from dataclasses import dataclass

from pptforge.design.errors import DesignValidationError
from pptforge.design.models import DesignModel
from pptforge.design.tokens import PALETTE_KEYS, normalize_hex_color
from pptforge.design.validation import (
    ensure_bool,
    ensure_int,
    ensure_sequence,
    ensure_str,
)

DIAGRAM_SCHEMA_VERSION = 1
DIAGRAM_KINDS: tuple[str, ...] = ("architecture", "flow", "hierarchy")
DIAGRAM_DIRECTIONS: tuple[str, ...] = ("right", "down")
MAX_DIAGRAM_NODES = 24
MAX_DIAGRAM_EDGES = 48
MAX_DIAGRAM_GROUPS = 12
_ID_RE = re.compile(r"^[A-Za-z0-9][A-Za-z0-9_.-]{0,31}$")
_TOKEN_RE = re.compile(r"[A-Za-z0-9_./:+-]+|\s+|.")


def _r2(value: float) -> float:
    return round(float(value), 2)


def _char_em(ch: str) -> float:
    if ch == " ":
        return 0.32
    if unicodedata.east_asian_width(ch) in ("W", "F"):
        return 1.0
    if ch in "ilI.,:;'|!()[]{}":
        return 0.32
    if ch in "MW@%":
        return 0.88
    return 0.68 if ch.isupper() else 0.56


def _width(text: str, size: int) -> float:
    return sum(_char_em(c) for c in text if c != "\n") * size


def _wrap_text(text: str, max_w: float, size: int) -> list[str]:
    limit = max_w / max(1, size)
    lines: list[str] = []
    for raw in text.split("\n"):
        raw = raw.strip()
        if not raw:
            continue
        cur, used = "", 0.0
        for ch in raw:
            em = _char_em(ch)
            if cur and used + em > limit + 1e-9:
                lines.append(cur.strip())
                cur, used = "", 0.0
                if ch == " ":
                    continue
            cur += ch
            used += em
        if cur.strip():
            lines.append(cur.strip())
    return lines or [""]


def _fit_text(
    text: str, max_w: float, max_h: float, base_px: int, min_px: int, line_h: float = 1.22
) -> tuple[str, int, float]:
    base, lo = max(1, int(base_px)), max(1, min(int(base_px), int(min_px)))
    for size in range(base, lo - 1, -1):
        lines = _wrap_text(text, max_w, size)
        height = len(lines) * size * line_h
        if height <= max_h + 0.01:
            return "\n".join(lines), size, height
    lines = _wrap_text(text, max_w, lo)
    return "\n".join(lines), lo, len(lines) * lo * line_h


def _req_id(value: object, field: str) -> str:
    text = ensure_str(value, field, max_length=32)
    if not _ID_RE.match(text):
        raise DesignValidationError("bad id", field=field)
    return text


@dataclass
class DiagramNode(DesignModel):
    id: str
    label: str
    detail: str = ""
    group: str = ""
    level: int | None = None
    emphasis: bool = False

    def validate(self) -> None:
        object.__setattr__(self, "id", _req_id(self.id, "node.id"))
        ensure_str(self.label, "node.label", max_length=80)
        ensure_str(self.detail, "node.detail", allow_empty=True, max_length=160)
        group = ensure_str(self.group, "node.group", allow_empty=True, max_length=32)
        if group and not _ID_RE.match(group):
            raise DesignValidationError("非法分组 id", field="node.group")
        if self.level is not None:
            ensure_int(self.level, "node.level", minimum=0, maximum=20)
        ensure_bool(self.emphasis, "node.emphasis")


@dataclass
class DiagramEdge(DesignModel):
    source: str
    target: str
    dashed: bool = False

    def validate(self) -> None:
        object.__setattr__(self, "source", _req_id(self.source, "edge.source"))
        object.__setattr__(self, "target", _req_id(self.target, "edge.target"))
        ensure_bool(self.dashed, "edge.dashed")


@dataclass
class DiagramGroup(DesignModel):
    id: str
    label: str
    level: int | None = None

    def validate(self) -> None:
        object.__setattr__(self, "id", _req_id(self.id, "group.id"))
        ensure_str(self.label, "group.label", max_length=40)
        if self.level is not None:
            ensure_int(self.level, "group.level", minimum=0, maximum=20)


def _cycle_edges(nodes: Sequence[DiagramNode], edges: Sequence[DiagramEdge]) -> set[int]:
    adj: dict[str, list[tuple[str, int]]] = {n.id: [] for n in nodes}
    for idx, e in enumerate(edges):
        adj[e.source].append((e.target, idx))
    state, back = {n.id: 0 for n in nodes}, set()

    def visit(nid: str) -> None:
        state[nid] = 1
        for target, idx in adj[nid]:
            if state[target] == 1:
                back.add(idx)
            elif state[target] == 0:
                visit(target)
        state[nid] = 2

    for node in nodes:
        if state[node.id] == 0:
            visit(node.id)
    return back


@dataclass
class DiagramSpec(DesignModel):
    kind: str
    nodes: tuple[DiagramNode, ...]
    edges: tuple[DiagramEdge, ...] = ()
    groups: tuple[DiagramGroup, ...] = ()
    direction: str = ""

    def validate(self) -> None:
        if self.kind not in DIAGRAM_KINDS:
            raise DesignValidationError("bad kind", field="kind")
        if self.direction not in ("", *DIAGRAM_DIRECTIONS):
            raise DesignValidationError("bad direction", field="direction")
        raw_nodes = ensure_sequence(self.nodes, "nodes")
        if not 1 <= len(raw_nodes) <= MAX_DIAGRAM_NODES:
            raise DesignValidationError(f"nodes 1..{MAX_DIAGRAM_NODES}", field="nodes")
        nodes, ids = [], set()
        for idx, item in enumerate(raw_nodes):
            if not isinstance(item, DiagramNode) or item.id in ids:
                raise DesignValidationError("bad node/id dup", field=f"nodes[{idx}]")
            ids.add(item.id)
            nodes.append(item)
        object.__setattr__(self, "nodes", tuple(nodes))
        raw_groups = ensure_sequence(self.groups, "groups")
        if len(raw_groups) > MAX_DIAGRAM_GROUPS:
            raise DesignValidationError(f"groups>{MAX_DIAGRAM_GROUPS}", field="groups")
        groups, gids = [], set()
        for idx, item in enumerate(raw_groups):
            if not isinstance(item, DiagramGroup) or item.id in gids:
                raise DesignValidationError("bad group/id dup", field=f"groups[{idx}]")
            gids.add(item.id)
            groups.append(item)
        object.__setattr__(self, "groups", tuple(groups))
        by_group = {g.id: g for g in groups}
        used = {g.id: 0 for g in groups}
        for idx, node in enumerate(nodes):
            if not node.group:
                continue
            group = by_group.get(node.group)
            if group is None:
                raise DesignValidationError("unknown group", field=f"nodes[{idx}].group")
            used[group.id] += 1
            if node.level is not None and group.level is not None and node.level != group.level:
                raise DesignValidationError("level conflict", field=f"nodes[{idx}]")
        if any(count == 0 for count in used.values()):
            raise DesignValidationError("empty group", field="groups")
        raw_edges = ensure_sequence(self.edges, "edges")
        if len(raw_edges) > MAX_DIAGRAM_EDGES:
            raise DesignValidationError(f"edges>{MAX_DIAGRAM_EDGES}", field="edges")
        edges, pairs = [], set()
        for idx, item in enumerate(raw_edges):
            if (not isinstance(item, DiagramEdge) or item.source not in ids
                    or item.target not in ids):
                raise DesignValidationError("bad edge/node", field=f"edges[{idx}]")
            if item.source == item.target or (item.source, item.target) in pairs:
                raise DesignValidationError("self/dup edge", field=f"edges[{idx}]")
            pairs.add((item.source, item.target))
            edges.append(item)
        object.__setattr__(self, "edges", tuple(edges))
        if self.kind == "hierarchy" and _cycle_edges(nodes, edges):
            raise DesignValidationError("hierarchy 图不允许存在环", field="edges")

    def resolved_direction(self) -> str:
        return self.direction or ("down" if self.kind == "hierarchy" else "right")


@dataclass(frozen=True)
class DiagramStyle:
    palette: Mapping[str, str]
    fonts: Mapping[str, str]
    weights: Mapping[str, int]
    label_px: int
    detail_px: int
    group_px: int
    node_min_w: int
    node_max_w: int
    node_min_h: int
    node_max_h: int
    node_pad: int
    node_gap: int
    group_pad: int
    group_gap: int
    layer_gap: int
    line_px: int

    def __post_init__(self) -> None:
        if set(self.palette) != set(PALETTE_KEYS):
            raise DesignValidationError("palette keys", field="style.palette")
        object.__setattr__(self, "palette", {
            k: "#" + normalize_hex_color(self.palette[k], f"style.palette.{k}")
            for k in PALETTE_KEYS
        })
        for role in ("display", "body", "mono"):
            ensure_str(self.fonts.get(role, ""), f"style.fonts.{role}")
        for key in ("body", "strong", "label", "display"):
            weight = self.weights.get(key)
            if (not isinstance(weight, int) or isinstance(weight, bool)
                    or not 100 <= weight <= 900 or weight % 100):
                raise DesignValidationError("weight%100", field=f"style.weights.{key}")
        for key in ("label_px", "detail_px", "group_px", "node_min_w", "node_max_w",
                    "node_min_h", "node_max_h", "node_pad", "line_px"):
            ensure_int(getattr(self, key), f"style.{key}", minimum=1)
        for key in ("node_gap", "group_pad", "group_gap", "layer_gap"):
            ensure_int(getattr(self, key), f"style.{key}", minimum=0)
        if (self.detail_px > self.label_px or self.node_min_w > self.node_max_w
                or self.node_min_h > self.node_max_h
                or self.node_pad * 2 >= min(self.node_min_w, self.node_min_h)):
            raise DesignValidationError("style size", field="style")


@dataclass(frozen=True)
class DiagramBox:
    role: str
    x: float
    y: float
    w: float
    h: float
    node_id: str = ""
    group_id: str = ""
    level: int = -1
    dashed: bool = False


@dataclass(frozen=True)
class DiagramSegment:
    x1: float
    y1: float
    x2: float
    y2: float
    dashed: bool = False
    arrow_end: bool = False
    edge_index: int = -1


@dataclass(frozen=True)
class DiagramText:
    x: float
    y: float
    w: float
    h: float
    text: str
    role: str
    size_px: int
    font: str = "body"
    weight: str = "body"
    align: str = "left"
    valign: str = "middle"
    line_height: float = 1.22
    emphasis: bool = False
    node_id: str = ""
    group_id: str = ""


@dataclass(frozen=True)
class DiagramLayout:
    kind: str
    direction: str
    bounds: tuple[float, float, float, float]
    layers: tuple[tuple[str, ...], ...]
    boxes: tuple[DiagramBox, ...]
    segments: tuple[DiagramSegment, ...]
    texts: tuple[DiagramText, ...]


def _assign_levels(spec: DiagramSpec) -> dict[str, int]:
    nodes = list(spec.nodes)
    groups = {g.id: g for g in spec.groups}
    explicit = {
        n.id: n.level if n.level is not None
        else groups[n.group].level if n.group else None
        for n in nodes
    }
    back = _cycle_edges(nodes, spec.edges)
    incoming: dict[str, list[str]] = {n.id: [] for n in nodes}
    for idx, edge in enumerate(spec.edges):
        if idx not in back:
            incoming[edge.target].append(edge.source)
    levels: dict[str, int] = {}

    def level(nid: str) -> int:
        if nid not in levels:
            fixed = explicit[nid]
            levels[nid] = fixed if fixed is not None else max(
                (level(src) + 1 for src in incoming[nid]), default=0
            )
        return levels[nid]

    for node in nodes:
        level(node.id)
    for group in spec.groups:
        used = {levels[n.id] for n in spec.nodes if n.group == group.id}
        if len(used) > 1:
            raise DesignValidationError(
                f"分组 {group.id!r} 成员须在同一层级：{sorted(used)}", field="groups"
            )
    return levels


def _runs(nodes: Sequence[DiagramNode]) -> list[list[DiagramNode]]:
    runs: list[list[DiagramNode]] = []
    for node in nodes:
        if runs and runs[-1][0].group == node.group:
            runs[-1].append(node)
        else:
            runs.append([node])
    return runs


def _req_height(node: DiagramNode, w: float, style: DiagramStyle) -> tuple[float, float]:
    gap = max(2.0, style.detail_px / 4.0)
    detail = (
        len(_wrap_text(node.detail, w, style.detail_px)) * style.detail_px * 1.18
        if node.detail.strip() else 0.0
    )
    extra = gap + detail if detail else 0.0
    base = len(_wrap_text(node.label, w, style.label_px)) * style.label_px * 1.22 + extra
    lo = max(1, min(style.label_px, style.detail_px))
    low = len(_wrap_text(node.label, w, lo)) * lo * 1.22 + extra
    return base + 2 * style.node_pad, low + 2 * style.node_pad


def _fit_node(
    node: DiagramNode, box: DiagramBox, style: DiagramStyle
) -> tuple[DiagramText, DiagramText | None]:
    pad = float(style.node_pad)
    cw, ch = box.w - 2 * pad, box.h - 2 * pad
    gap = max(2.0, style.detail_px / 4.0)
    detail_text, detail_h = "", 0.0
    if node.detail.strip():
        detail_text = "\n".join(_wrap_text(node.detail, cw, style.detail_px))
        detail_h = (detail_text.count("\n") + 1) * style.detail_px * 1.18
    avail = ch - (gap + detail_h if detail_text else 0.0)
    if avail <= 0:
        raise DesignValidationError("node text overflow", field="nodes")
    label_text, size, label_h = _fit_text(
        node.label, cw, avail, style.label_px, max(1, min(style.label_px, style.detail_px))
    )
    if label_h > avail + 0.51:
        raise DesignValidationError("label overflow", field="nodes")
    total = label_h + (gap + detail_h if detail_text else 0.0)
    top = box.y + (box.h - total) / 2.0
    label = DiagramText(
        _r2(box.x + pad), _r2(top), _r2(cw), _r2(label_h), label_text,
        "diagram-node-label", size, "display", "strong", emphasis=node.emphasis,
        node_id=node.id,
    )
    detail_box = None
    if detail_text:
        detail_box = DiagramText(
            _r2(box.x + pad), _r2(top + label_h + gap), _r2(cw), _r2(detail_h),
            detail_text, "diagram-node-detail", style.detail_px, "body", "body",
            line_height=1.18, emphasis=node.emphasis, node_id=node.id,
        )
    return label, detail_box


def _simplify(points: Sequence[tuple[float, float]]) -> list[tuple[float, float]]:
    pts: list[tuple[float, float]] = []
    for pt in points:
        if not pts or abs(pt[0] - pts[-1][0]) > 0.01 or abs(pt[1] - pts[-1][1]) > 0.01:
            pts.append(pt)
    return pts


def layout_diagram(
    spec: DiagramSpec, *, x: float, y: float, width: float, height: float, style: DiagramStyle
) -> DiagramLayout:
    if not isinstance(spec, DiagramSpec) or not isinstance(style, DiagramStyle):
        raise DesignValidationError("bad spec/style", field="spec")
    x, y, width, height = float(x), float(y), float(width), float(height)
    if width <= 0 or height <= 0:
        raise DesignValidationError("bad bounds", field="bounds")
    direction = spec.resolved_direction()
    right = direction == "right"
    levels = _assign_levels(spec)
    sorted_levels = sorted(set(levels.values()))
    rank = {lvl: i for i, lvl in enumerate(sorted_levels)}
    count = len(sorted_levels)
    group_order = {g.id: i for i, g in enumerate(spec.groups)}
    node_order = {n.id: i for i, n in enumerate(spec.nodes)}
    ordered = sorted(
        spec.nodes, key=lambda n: (group_order.get(n.group, len(spec.groups)), node_order[n.id])
    )
    layers: list[list[DiagramNode]] = [[] for _ in range(count)]
    for node in ordered:
        layers[rank[levels[node.id]]].append(node)
    layer_ids = tuple(tuple(n.id for n in layer) for layer in layers)

    has_groups = bool(spec.groups)
    channel = max(2.0, float(style.line_px * 2))
    lp = channel
    band = int(math.ceil(style.group_px * 2.4 + 2 * lp))
    outer = (style.group_pad + band if has_groups else 0) + channel
    ax, ay, aw, ah = x + outer, y + outer, width - 2 * outer, height - 2 * outer
    if aw <= 1 or ah <= 1:
        raise DesignValidationError("tiny bounds", field="bounds")
    if right:
        main_start, cross_start, main_extent, cross_extent = ax, ay, aw, ah
        start_ch, end_ch = x + channel / 2, x + width - channel / 2
        cross_low, cross_high = y + channel / 2, y + height - channel / 2
    else:
        main_start, cross_start, main_extent, cross_extent = ay, ax, ah, aw
        start_ch, end_ch = y + channel / 2, y + height - channel / 2
        cross_low, cross_high = x + channel / 2, x + width - channel / 2
    run_gap = (
        max(float(style.group_gap), 2 * style.group_pad + band + 2 * style.line_px)
        if has_groups else float(style.node_gap)
    )

    def extra_of(layer: Sequence[DiagramNode]) -> float:
        runs = _runs(layer)
        return (len(layer) - len(runs)) * style.node_gap + max(0, len(runs) - 1) * run_gap

    gap = float(style.layer_gap)
    cell = (main_extent - gap * (count - 1)) / count if count > 1 else main_extent
    if cell < 1.0:
        gap, cell = 0.0, main_extent / count
    if cell < 1.0:
        raise DesignValidationError("tiny layers", field="bounds")
    cap_cross = min((cross_extent - extra_of(layer)) / len(layer) for layer in layers)
    if cap_cross < 1.0:
        raise DesignValidationError("tiny nodes", field="bounds")

    if right:
        node_w, node_h = min(cell, float(style.node_max_w)), min(
            cap_cross, float(style.node_max_h)
        )
        content_w = node_w - 2 * style.node_pad
    else:
        node_h, node_w = min(cell, float(style.node_max_h)), min(
            cap_cross, float(style.node_max_w)
        )
        content_w = node_w - 2 * style.node_pad
        if node_h - 2 * style.node_pad < 4:
            raise DesignValidationError("too short", field="bounds")
    if content_w < 4:
        raise DesignValidationError("too narrow", field="bounds")
    req = [_req_height(n, content_w, style) for n in spec.nodes]
    if right:
        node_h = min(node_h, max(float(style.node_min_h), max(r[0] for r in req)))
    if node_h < max(r[1] for r in req) - 0.01:
        raise DesignValidationError("text overflow", field="bounds")

    size_main, size_cross = (node_w, node_h) if right else (node_h, node_w)
    main_slots = [main_start + ri * (cell + gap) for ri in range(count)]
    boxes: list[DiagramBox] = []
    node_boxes: dict[str, DiagramBox] = {}
    for ri, layer in enumerate(layers):
        main_pos = main_slots[ri] + (cell - size_main) / 2
        runs = _runs(layer)
        cursor = cross_start + (cross_extent - len(layer) * size_cross - extra_of(layer)) / 2
        for run_idx, run in enumerate(runs):
            for ni, node in enumerate(run):
                if right:
                    bx, by, bw, bh = main_pos, cursor, size_main, size_cross
                else:
                    bx, by, bw, bh = cursor, main_pos, size_cross, size_main
                box = DiagramBox(
                    "diagram-node-emphasis" if node.emphasis else "diagram-node",
                    _r2(bx), _r2(by), _r2(bw), _r2(bh),
                    node.id, node.group, levels[node.id], False,
                )
                boxes.append(box)
                node_boxes[node.id] = box
                cursor += size_cross + (style.node_gap if ni < len(run) - 1 else 0)
            if run_idx < len(runs) - 1:
                cursor += run_gap

    group_boxes: list[DiagramBox] = []
    for group in spec.groups:
        members = [node_boxes[n.id] for n in spec.nodes if n.group == group.id]
        min_x, min_y = min(b.x for b in members), min(b.y for b in members)
        max_x, max_y = max(b.x + b.w for b in members), max(b.y + b.h for b in members)
        gx, gy = max(x, min_x - style.group_pad), max(y, min_y - style.group_pad - band)
        gx2 = min(x + width, max_x + style.group_pad)
        gy2 = min(y + height, max_y + style.group_pad)
        group_boxes.append(DiagramBox(
            "diagram-group", _r2(gx), _r2(gy), _r2(gx2 - gx), _r2(gy2 - gy),
            group_id=group.id, level=levels[members[0].node_id], dashed=True,
        ))

    def gap_after(i: int) -> float:
        return main_slots[i] + cell + gap / 2 if i < count - 1 else end_ch

    def gap_before(i: int) -> float:
        return main_slots[i] - gap / 2 if i > 0 else start_ch

    def to_xy(main_pos: float, cross_pos: float) -> tuple[float, float]:
        return (main_pos, cross_pos) if right else (cross_pos, main_pos)

    def edge_anchor(box: DiagramBox, end: bool) -> tuple[float, float]:
        if right:
            return (box.x + box.w if end else box.x, box.y + box.h / 2)
        return (box.y + box.h if end else box.y, box.x + box.w / 2)

    segments: list[DiagramSegment] = []
    for edge_idx, edge in enumerate(spec.edges):
        s, t = node_boxes[edge.source], node_boxes[edge.target]
        ls, lt = rank[levels[edge.source]], rank[levels[edge.target]]
        s_end, sc = edge_anchor(s, True)
        s_start, _ = edge_anchor(s, False)
        t_start, tc = edge_anchor(t, False)
        t_end, _ = edge_anchor(t, True)
        ch = cross_low if min(sc, tc) - cross_low <= cross_high - max(sc, tc) else cross_high
        if lt > ls:
            if lt == ls + 1:
                mid = gap_after(ls)
                points = [(s_end, sc), (mid, sc), (mid, tc), (t_start, tc)]
            else:
                g1, g2 = gap_after(ls), gap_before(lt)
                points = [(s_end, sc), (g1, sc), (g1, ch), (g2, ch), (g2, tc), (t_start, tc)]
        elif lt < ls:
            g1, g2 = gap_before(ls), gap_after(lt)
            points = [(s_start, sc), (g1, sc), (g1, ch), (g2, ch), (g2, tc), (t_end, tc)]
        else:
            points = [(s_end, sc), (end_ch, sc), (end_ch, tc), (t_end, tc)]
        xy = [to_xy(m, c) for m, c in _simplify(points)]
        for i in range(1, len(xy)):
            (x1, y1), (x2, y2) = xy[i - 1], xy[i]
            if abs(x1 - x2) <= 0.01 and abs(y1 - y2) <= 0.01:
                continue
            segments.append(DiagramSegment(
                _r2(x1), _r2(y1), _r2(x2), _r2(y2), edge.dashed, i == len(xy) - 1, edge_idx,
            ))

    texts: list[DiagramText] = []
    for group, gbox in zip(spec.groups, group_boxes, strict=True):
        lw, lh = max(4.0, gbox.w - 2 * lp), max(4.0, band - 2 * lp)
        wrapped, size, th = _fit_text(
            group.label, lw, lh, style.group_px, max(1, style.group_px * 3 // 4), 1.2
        )
        texts.append(DiagramText(
            _r2(gbox.x + lp), _r2(gbox.y + lp), _r2(lw), _r2(min(th, lh)), wrapped,
            "diagram-group-label", size, "mono", "label", "left", "top", 1.2, group_id=group.id,
        ))
    by_id = {n.id: n for n in spec.nodes}
    for box in boxes:
        label, detail = _fit_node(by_id[box.node_id], box, style)
        texts.append(label)
        if detail is not None:
            texts.append(detail)
    return DiagramLayout(
        spec.kind, direction, (_r2(x), _r2(y), _r2(width), _r2(height)), layer_ids,
        tuple(group_boxes + boxes), tuple(segments), tuple(texts),
    )


def _fmt(value: float) -> str:
    return (f"{float(value):.2f}".rstrip("0").rstrip(".")) or "0"


def _svg_text(text: DiagramText, style: DiagramStyle) -> str:
    pal = style.palette
    color = {
        "diagram-node-label": pal["on_accent"] if text.emphasis else pal["ink"],
        "diagram-node-detail": pal["on_accent"] if text.emphasis else pal["muted"],
        "diagram-group-label": pal["accent"],
    }.get(text.role, pal["muted"])
    lines = text.text.split("\n")
    step = text.size_px * text.line_height
    if text.valign == "top":
        first = text.y + step / 2
    elif text.valign == "bottom":
        first = text.y + text.h - step / 2 - (len(lines) - 1) * step
    else:
        first = text.y + text.h / 2 - (len(lines) - 1) * step / 2
    xa, anchor = (
        (text.x + text.w / 2, "middle") if text.align == "center"
        else (text.x + text.w, "end") if text.align == "right" else (text.x, "start")
    )
    font = _html.escape(style.fonts.get(text.font, style.fonts["body"]), quote=True)
    spans = "".join(
        f'<tspan x="{_fmt(xa)}" y="{_fmt(first + i * step)}">'
        f"{_html.escape(line, quote=False)}</tspan>"
        for i, line in enumerate(lines)
    )
    return (
        f'<text font-family="{font}" font-size="{text.size_px}" '
        f'font-weight="{style.weights.get(text.weight, style.weights["body"])}" '
        f'fill="{color}" text-anchor="{anchor}" dominant-baseline="central" '
        f'data-pptf-role="{_html.escape(text.role, quote=True)}">{spans}</text>'
    )


def layout_to_svg(layout: DiagramLayout, style: DiagramStyle) -> str:
    if not isinstance(layout, DiagramLayout) or not isinstance(style, DiagramStyle):
        raise DesignValidationError("bad layout/style", field="layout")
    x, y, w, h = layout.bounds
    pal, lw = style.palette, style.line_px
    dash = f' stroke-dasharray="{lw * 3} {lw * 2}"'
    parts = [
        f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="{_fmt(x)} {_fmt(y)} {_fmt(w)} '
        f'{_fmt(h)}" width="{_fmt(w)}" height="{_fmt(h)}" role="img" '
        f'data-pptf-diagram-kind="{_html.escape(layout.kind, quote=True)}" '
        f'data-pptf-diagram-direction="{_html.escape(layout.direction, quote=True)}">',
        '<defs><marker id="pptf-diagram-arrow" viewBox="0 0 10 10" refX="9" refY="5" '
        f'markerWidth="7" markerHeight="7" orient="auto-start-reverse">'
        f'<path d="M 0 0 L 10 5 L 0 10 z" fill="{pal["muted"]}"/></marker></defs>',
        f'<rect x="{_fmt(x)}" y="{_fmt(y)}" width="{_fmt(w)}" height="{_fmt(h)}" '
        f'fill="{pal["background"]}" data-pptf-role="diagram-background"/>',
    ]
    for box in layout.boxes:
        role = _html.escape(box.role, quote=True)
        if box.role == "diagram-group":
            fill, stroke = "none", pal["rule"]
        elif box.role == "diagram-node-emphasis":
            fill, stroke = pal["accent"], pal["accent"]
        else:
            fill, stroke = pal["surface"], pal["rule"]
        extra = f' data-pptf-node="{_html.escape(box.node_id, quote=True)}"' if box.node_id else ""
        if box.group_id:
            extra += f' data-pptf-group="{_html.escape(box.group_id, quote=True)}"'
        parts.append(
            f'<rect x="{_fmt(box.x)}" y="{_fmt(box.y)}" width="{_fmt(box.w)}" '
            f'height="{_fmt(box.h)}" fill="{fill}" stroke="{stroke}" stroke-width="{lw}"'
            f'{dash if box.dashed else ""} data-pptf-role="{role}"{extra}/>'
        )
    for seg in layout.segments:
        arrow = ' marker-end="url(#pptf-diagram-arrow)"' if seg.arrow_end else ""
        parts.append(
            f'<line x1="{_fmt(seg.x1)}" y1="{_fmt(seg.y1)}" x2="{_fmt(seg.x2)}" '
            f'y2="{_fmt(seg.y2)}" stroke="{pal["muted"]}" stroke-width="{lw}" '
            f'stroke-linecap="square"{dash if seg.dashed else ""}{arrow} '
            f'data-pptf-role="diagram-edge" data-pptf-edge="{seg.edge_index}"/>'
        )
    parts.extend(_svg_text(t, style) for t in layout.texts)
    parts.append("</svg>")
    return "\n".join(parts)


def render_diagram_svg(
    spec: DiagramSpec, *, x: float = 0.0, y: float = 0.0, width: float, height: float,
    style: DiagramStyle,
) -> str:
    return layout_to_svg(
        layout_diagram(spec, x=x, y=y, width=width, height=height, style=style), style
    )


def render_diagram_html(
    spec: DiagramSpec, *, x: float = 0.0, y: float = 0.0, width: float, height: float,
    style: DiagramStyle, caption: str = "",
) -> str:
    svg = render_diagram_svg(spec, x=x, y=y, width=width, height=height, style=style)
    cap = (f"<figcaption>{_html.escape(caption, quote=False)}</figcaption>"
           if caption.strip() else "")
    return (
        f'<figure class="pptf-diagram" '
        f'data-pptf-diagram-kind="{_html.escape(spec.kind, quote=True)}" '
        f'data-pptf-diagram-nodes="{len(spec.nodes)}">{svg}{cap}</figure>'
    )


__all__ = [
    "DIAGRAM_DIRECTIONS", "DIAGRAM_KINDS", "DIAGRAM_SCHEMA_VERSION",
    "MAX_DIAGRAM_EDGES", "MAX_DIAGRAM_GROUPS", "MAX_DIAGRAM_NODES",
    "DiagramBox", "DiagramEdge", "DiagramGroup", "DiagramLayout", "DiagramNode",
    "DiagramSegment", "DiagramSpec", "DiagramStyle", "DiagramText",
    "layout_diagram", "layout_to_svg", "render_diagram_html", "render_diagram_svg",
]
