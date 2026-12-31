"""AESTH-011 确定性架构/流程图组件：DiagramSpec → 布局 / SVG，离线无 LLM/网络。"""
from __future__ import annotations

import hashlib
import html as _html
import math
import re
import unicodedata
from collections.abc import Mapping, Sequence
from dataclasses import dataclass
from types import MappingProxyType
from typing import Any, NoReturn, Self

from pptforge.design.errors import DesignValidationError
from pptforge.design.models import DesignModel
from pptforge.design.tokens import PALETTE_KEYS, normalize_hex_color
from pptforge.design.validation import (
    ensure_int,
    ensure_keys,
    ensure_mapping,
    ensure_sequence,
    ensure_str,
)

DIAGRAM_KINDS: tuple[str, ...] = ("architecture", "flow", "hierarchy")
DIAGRAM_DIRECTIONS: tuple[str, ...] = ("right", "down")
MAX_NODES = 120
_ID_RE = re.compile(r"^[A-Za-z0-9][A-Za-z0-9_.-]{0,31}\Z")


def _fail(message: str, field: str) -> NoReturn:
    raise DesignValidationError(message, field=field)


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
    limit, lines = max_w / max(1, size), []
    for raw in text.split("\n"):
        cur, used = "", 0.0
        for ch in raw.strip():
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


def _fit_lines(
    text: str, max_w: float, max_h: float, base_px: int, min_px: int,
    line_h: float = 1.22, truncate: bool = False,
) -> tuple[list[str], int]:
    base, lo = max(1, int(base_px)), max(1, min(int(base_px), int(min_px)))

    def ok(lines: list[str], s: int) -> bool:
        return (len(lines) * s * line_h <= max_h + 0.01
                and all(_width(x, s) <= max_w + 0.01 for x in lines))

    for s in range(base, lo - 1, -1):
        lines = _wrap_text(text, max_w, s)
        if ok(lines, s):
            return lines, s
    s, lines = lo, _wrap_text(text, max_w, lo)
    if truncate:
        if not ok(lines, s):
            s = max(1, min(s, int(max_w)))
            lines = _wrap_text(text, max_w, s)
        n = max(1, int((max_h + 0.01) / (s * line_h)))
        if len(lines) > n:
            lines = lines[:n]
            tail = lines[-1]
            while tail and _width(tail + "…", s) > max_w + 0.01:
                tail = tail[:-1]
            lines[-1] = tail + "…" if tail else "…"
    return lines, s


def _req_id(value: object, field: str) -> str:
    raw = ensure_str(value, field, max_length=32)
    text = raw.strip()
    if (not text or any(ord(c) < 32 or ord(c) == 127 for c in raw)
            or not _ID_RE.fullmatch(text)):
        _fail("bad id", field)
    return text


def _check_label(value: object, field: str, max_length: int) -> str:
    text = ensure_str(value, field, max_length=max_length)
    if any(not (ch in "\n\t" or (0x20 <= ord(ch) <= 0xD7FF and ord(ch) != 0x7F)
                or 0xE000 <= ord(ch) <= 0xFFFD or 0x10000 <= ord(ch) <= 0x10FFFF)
           for ch in text):
        _fail("invalid char in label", field)
    return text


@dataclass
class DiagramNode(DesignModel):
    id: str
    label: str
    group: str = ""
    level: int | None = None

    def validate(self) -> None:
        object.__setattr__(self, "id", _req_id(self.id, "node.id"))
        _check_label(self.label, "node.label", 80)
        raw_group = "" if self.group is None else ensure_str(
            self.group, "node.group", allow_empty=True, max_length=32)
        if any(ord(c) < 32 or ord(c) == 127 for c in raw_group):
            _fail("bad group", "node.group")
        group = raw_group.strip()
        if group and not _ID_RE.fullmatch(group):
            _fail("bad group", "node.group")
        object.__setattr__(self, "group", group)
        if self.level is not None:
            ensure_int(self.level, "node.level", minimum=0, maximum=20)

    def to_dict(self) -> dict[str, Any]:
        out: dict[str, Any] = {"id": self.id, "label": self.label}
        if self.group:
            out["group"] = self.group
        if self.level is not None:
            out["level"] = self.level
        return out

    @classmethod
    def from_dict(cls, data: Mapping[str, Any]) -> Self:
        m = ensure_mapping(data, "diagram.node")
        ensure_keys(m, "diagram.node", required=("id", "label"),
                    allowed=("id", "label", "group", "level"))
        return cls(id=m["id"], label=m["label"], group=m.get("group", ""),
                   level=m.get("level"))


@dataclass
class DiagramEdge(DesignModel):
    source: str
    target: str

    def validate(self) -> None:
        object.__setattr__(self, "source", _req_id(self.source, "edge.source"))
        object.__setattr__(self, "target", _req_id(self.target, "edge.target"))

    def to_dict(self) -> dict[str, Any]:
        return {"source": self.source, "target": self.target}

    @classmethod
    def from_dict(cls, data: Mapping[str, Any]) -> Self:
        m = ensure_mapping(data, "diagram.edge")
        ensure_keys(m, "diagram.edge", required=("source", "target"),
                    allowed=("source", "target"))
        return cls(source=m["source"], target=m["target"])


@dataclass
class DiagramGroup(DesignModel):
    id: str
    label: str
    level: int | None = None

    def validate(self) -> None:
        object.__setattr__(self, "id", _req_id(self.id, "group.id"))
        object.__setattr__(self, "label", _check_label(self.label, "group.label", 40))
        if self.level is not None:
            ensure_int(self.level, "group.level", minimum=0, maximum=20)

    def to_dict(self) -> dict[str, Any]:
        out: dict[str, Any] = {"id": self.id, "label": self.label}
        if self.level is not None:
            out["level"] = self.level
        return out

    @classmethod
    def from_dict(cls, data: Mapping[str, Any]) -> Self:
        m = ensure_mapping(data, "diagram.group")
        ensure_keys(m, "diagram.group", required=("id", "label"),
                    allowed=("id", "label", "level"))
        return cls(id=m["id"], label=m["label"], level=m.get("level"))


def group_band_px(group_px: int, line_px: int) -> int:
    return int(math.ceil(group_px * 2.4 + 2 * max(2.0, float(line_px * 2))))


def min_layer_gap(group_pad: int, group_px: int, line_px: int) -> int:
    return 2 * group_pad + group_band_px(group_px, line_px) + 4 * line_px


def _cycle_edges(nodes: Sequence[DiagramNode], edges: Sequence[DiagramEdge]) -> set[int]:
    adj: dict[str, list[tuple[str, int]]] = {n.id: [] for n in nodes}
    for i, e in enumerate(edges):
        adj[e.source].append((e.target, i))
    state, back = {n.id: 0 for n in nodes}, set()

    def visit(u: str) -> None:
        state[u] = 1
        for v, i in adj[u]:
            if state[v] == 1:
                back.add(i)
            elif state[v] == 0:
                visit(v)
        state[u] = 2

    for n in nodes:
        if state[n.id] == 0:
            visit(n.id)
    return back


@dataclass
class DiagramSpec(DesignModel):
    kind: str
    nodes: tuple[DiagramNode, ...]
    edges: tuple[DiagramEdge, ...] = ()
    groups: tuple[DiagramGroup, ...] = ()
    direction: str = ""

    def validate(self) -> None:
        if self.kind not in DIAGRAM_KINDS or self.direction not in ("", *DIAGRAM_DIRECTIONS):
            _fail("bad kind/direction", "kind")
        raw = ensure_sequence(self.nodes, "nodes")
        if not 1 <= len(raw) <= MAX_NODES:
            _fail("nodes count", "nodes")
        nodes: list[DiagramNode] = []
        ids: set[str] = set()
        for it in raw:
            if not isinstance(it, DiagramNode):
                _fail("bad node", "nodes")
            it.validate()
            if it.id in ids:
                _fail("dup node", "nodes")
            ids.add(it.id)
            nodes.append(it)
        object.__setattr__(self, "nodes", tuple(nodes))
        gl: list[DiagramGroup] = []
        gids: set[str] = set()
        for it in ensure_sequence(self.groups, "groups"):
            if not isinstance(it, DiagramGroup):
                _fail("bad group", "groups")
            it.validate()
            if it.id in gids:
                _fail("dup group", "groups")
            gids.add(it.id)
            gl.append(it)
        object.__setattr__(self, "groups", tuple(gl))
        by = {g.id: g for g in gl}
        used = {g.id: 0 for g in gl}
        for n in nodes:
            if n.group:
                g = by.get(n.group)
                if g is None:
                    _fail("unknown group", "nodes")
                used[g.id] += 1
                if n.level is not None and g.level is not None and n.level != g.level:
                    _fail("level conflict", "nodes")
        if 0 in used.values():
            _fail("empty group", "groups")
        raw = ensure_sequence(self.edges, "edges")
        el: list[DiagramEdge] = []
        seen: set[tuple[str, str]] = set()
        for it in raw:
            if not isinstance(it, DiagramEdge):
                _fail("bad edge", "edges")
            it.validate()
            if it.source not in ids or it.target not in ids:
                _fail("bad edge/node", "edges")
            pair = (it.source, it.target)
            if it.source == it.target or pair in seen:
                _fail("self/dup edge", "edges")
            seen.add(pair)
            el.append(it)
        object.__setattr__(self, "edges", tuple(el))
        if self.kind == "hierarchy" and _cycle_edges(nodes, el):
            _fail("hierarchy 图不允许存在环", "edges")

    def resolved_direction(self) -> str:
        return self.direction or ("down" if self.kind == "hierarchy" else "right")

    def to_dict(self) -> dict[str, Any]:
        out: dict[str, Any] = {"kind": self.kind, "nodes": [n.to_dict() for n in self.nodes]}
        if self.edges:
            out["edges"] = [e.to_dict() for e in self.edges]
        if self.groups:
            out["groups"] = [g.to_dict() for g in self.groups]
        if self.direction:
            out["direction"] = self.direction
        return out

    @classmethod
    def from_dict(cls, data: Mapping[str, Any]) -> Self:
        m = ensure_mapping(data, "diagram")
        ensure_keys(m, "diagram", required=("kind", "nodes"),
                    allowed=("kind", "nodes", "edges", "groups", "direction"))
        return cls(
            kind=m["kind"],
            nodes=tuple(DiagramNode.from_dict(x)
                        for x in ensure_sequence(m["nodes"], "diagram.nodes")),
            edges=tuple(DiagramEdge.from_dict(x)
                        for x in ensure_sequence(m.get("edges", ()), "diagram.edges")),
            groups=tuple(DiagramGroup.from_dict(x)
                         for x in ensure_sequence(m.get("groups", ()), "diagram.groups")),
            direction=m.get("direction", ""),
        )


@dataclass(frozen=True)
class DiagramStyle:
    palette: Mapping[str, str]
    fonts: Mapping[str, str]
    weights: Mapping[str, int]
    label_px: int
    group_px: int
    node_min_w: int
    node_max_w: int
    node_max_h: int
    node_pad: int
    node_gap: int
    group_pad: int
    group_gap: int
    layer_gap: int
    line_px: int

    def __post_init__(self) -> None:
        if not isinstance(self.palette, Mapping) or set(self.palette) != set(PALETTE_KEYS):
            _fail("palette keys", "style.palette")
        object.__setattr__(self, "palette", MappingProxyType({
            k: "#" + normalize_hex_color(self.palette[k], f"style.palette.{k}").lstrip("#")
            for k in PALETTE_KEYS}))
        if not isinstance(self.fonts, Mapping) or not isinstance(self.weights, Mapping):
            _fail("bad mappings", "style")
        object.__setattr__(self, "fonts", MappingProxyType({
            r: ensure_str(self.fonts.get(r, ""), "style.fonts")
            for r in ("display", "body", "mono")}))
        object.__setattr__(self, "weights", MappingProxyType({
            k: ensure_int(self.weights.get(k), f"style.weights.{k}", minimum=100, maximum=900)
            for k in ("body", "strong", "label", "display")}))
        for key in ("label_px", "group_px", "node_min_w", "node_max_w", "node_max_h",
                    "node_pad", "line_px"):
            ensure_int(getattr(self, key), "style", minimum=1)
        for key in ("node_gap", "group_pad", "group_gap", "layer_gap"):
            ensure_int(getattr(self, key), "style", minimum=0)
        if (self.node_min_w > self.node_max_w or self.node_pad * 2 >= self.node_min_w
                or self.layer_gap < min_layer_gap(self.group_pad, self.group_px, self.line_px)):
            _fail("style constraints", "style")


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


@dataclass(frozen=True)
class DiagramSegment:
    x1: float
    y1: float
    x2: float
    y2: float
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
    explicit = {n.id: n.level if n.level is not None else groups[n.group].level
                if n.group else None for n in nodes}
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
    return levels


def _runs(nodes: Sequence[DiagramNode]) -> list[list[DiagramNode]]:
    runs: list[list[DiagramNode]] = []
    for node in nodes:
        if runs and runs[-1][0].group == node.group:
            runs[-1].append(node)
        else:
            runs.append([node])
    return runs


def _shrink_floor_px(base: int) -> int:
    base = max(1, base)
    return max(1, min(base, max(26, base * 3 // 4)))


def _trim_line(line: str, lw: float, size: int, ell: str) -> str:
    while line and _width(line + ell, size) > lw + 0.01:
        line = line[:-1]
    return line + ell if line else (ell if _width(ell, size) <= lw + 0.01 else "")


def _clip_lines(text: str, lw: float, lh: float, size: int, lh_mul: float) -> list[str]:
    if not text.strip() or size * lh_mul > lh + 0.51:
        return []
    wrap = _wrap_text(text, lw, size)
    if not wrap:
        return []
    cap = max(1, int((lh + 0.51) / (size * lh_mul)))
    kept = wrap[:cap]
    ell = "…" if _width("…", size) <= lw + 0.01 else ""
    out: list[str] = []
    clipped = len(wrap) > cap
    for line in kept:
        if _width(line, size) <= lw + 0.01:
            out.append(line)
        else:
            out.append(_trim_line(line, lw, size, ell))
            clipped = True
    if clipped and out and ell:
        out[-1] = _trim_line(out[-1], lw, size, ell)
    return [line for line in out if line]


def _fit_node(node: DiagramNode, box: DiagramBox, style: DiagramStyle) -> DiagramText:
    pad = float(style.node_pad)
    cw, ch = box.w - 2 * pad, box.h - 2 * pad
    if not node.label.strip():
        return DiagramText(box.x + pad, box.y + box.h / 2.0, max(0.0, cw), 0.0, "",
                           "diagram-node-label", style.label_px)
    if ch <= 0:
        _fail("node text overflow", "nodes")
    min_px = _shrink_floor_px(style.label_px)
    lines, size = _fit_lines(node.label, cw, ch, style.label_px, min_px)
    label_h = len(lines) * size * 1.22
    if not lines or label_h > ch + 0.51 or any(_width(line, size) > cw + 0.01 for line in lines):
        size = min_px
        head = node.label.strip()[:1]
        if not head or _width(head, size) > cw + 0.01:
            _fail("label overflow", "nodes")
        lines = _clip_lines(node.label, cw, ch, size, 1.22)
        label_h = len(lines) * size * 1.22
        if (not lines or label_h > ch + 0.51
                or any(_width(line, size) > cw + 0.01 for line in lines)):
            _fail("label overflow", "nodes")
    top = box.y + (box.h - label_h) / 2.0
    return DiagramText(
        box.x + pad, top, cw, label_h, "\n".join(lines),
        "diagram-node-label", size)


def _simplify(points: Sequence[tuple[float, float]]) -> list[tuple[float, float]]:
    out: list[tuple[float, float]] = []
    for pt in points:
        if out and abs(pt[0] - out[-1][0]) <= 0.01 and abs(pt[1] - out[-1][1]) <= 0.01:
            continue
        while len(out) >= 2:
            a, b = out[-2], out[-1]
            if ((abs(a[0] - b[0]) <= 0.01 and abs(b[0] - pt[0]) <= 0.01)
                    or (abs(a[1] - b[1]) <= 0.01 and abs(b[1] - pt[1]) <= 0.01)):
                out.pop()
            else:
                break
        out.append(pt)
    return out


def layout_diagram(
    spec: DiagramSpec, *, x: float, y: float, width: float, height: float, style: DiagramStyle
) -> DiagramLayout:
    if not isinstance(spec, DiagramSpec) or not isinstance(style, DiagramStyle):
        _fail("bad spec/style", "spec")
    spec.validate()
    st = style
    x, y, width, height = (_num(v, "bounds") for v in (x, y, width, height))
    if width <= 0 or height <= 0:
        _fail("bad bounds", "bounds")
    direction = spec.resolved_direction()
    right = direction == "right"
    levels = _assign_levels(spec)
    sl = sorted(set(levels.values()))
    rank = {v: i for i, v in enumerate(sl)}
    cnt = len(sl)
    go = {g.id: i for i, g in enumerate(spec.groups)}
    no = {n.id: i for i, n in enumerate(spec.nodes)}
    ordered = sorted(spec.nodes, key=lambda n: (go.get(n.group, len(spec.groups)), no[n.id]))
    layers: list[list[DiagramNode]] = [[] for _ in range(cnt)]
    for nd in ordered:
        layers[rank[levels[nd.id]]].append(nd)
    layer_ids = tuple(tuple(n.id for n in layer) for layer in layers)
    has_groups = bool(spec.groups)
    channel = max(2.0, float(st.line_px * 2))
    band = group_band_px(st.group_px, st.line_px)
    outer = (st.group_pad + band if has_groups else 0) + channel
    ax, ay, aw, ah = x + outer, y + outer, width - 2 * outer, height - 2 * outer
    if aw <= 1 or ah <= 1:
        _fail("tiny bounds", "bounds")
    if right:
        ms, cs, main, cross = ax, ay, aw, ah
        cl, chh = y + channel / 2, y + height - channel / 2
    else:
        ms, cs, main, cross = ay, ax, ah, aw
        cl, chh = x + channel / 2, x + width - channel / 2
    run_gap = (max(float(st.group_gap), 2 * st.group_pad + band + 2 * st.line_px)
               if has_groups else float(st.node_gap))

    def extra(layer: Sequence[DiagramNode]) -> float:
        runs = _runs(layer)
        return (len(layer) - len(runs)) * st.node_gap + max(0, len(runs) - 1) * run_gap

    gap = float(st.layer_gap)
    cell = (main - gap * (cnt - 1)) / cnt if cnt > 1 else main
    if cell < 1.0:
        if has_groups:
            _fail("no room for group gap", "bounds")
        gap, cell = 0.0, main / cnt
    if cell < 1.0:
        _fail("tiny layers", "bounds")
    cap = min((cross - extra(layer)) / len(layer) for layer in layers)
    if cap < 1.0:
        _fail("tiny nodes", "bounds")
    if right:
        if cell < st.node_min_w:
            _fail("bounds below node_min_w", "bounds")
        nw, nh = min(cell, float(st.node_max_w)), min(cap, float(st.node_max_h))
    else:
        if cap < st.node_min_w:
            _fail("bounds below node_min_w", "bounds")
        nh, nw = min(cell, float(st.node_max_h)), min(cap, float(st.node_max_w))
        if nh - 2 * st.node_pad < 4:
            _fail("too short", "bounds")
    if nw - 2 * st.node_pad < 4:
        _fail("too narrow", "bounds")
    smo, scr = (nw, nh) if right else (nh, nw)
    slots = [ms + i * (cell + gap) for i in range(cnt)]
    boxes: list[DiagramBox] = []
    nb: dict[str, DiagramBox] = {}
    for ri, layer in enumerate(layers):
        mp = slots[ri] + (cell - smo) / 2
        runs = _runs(layer)
        cur = cs + (cross - len(layer) * scr - extra(layer)) / 2
        for run_i, run in enumerate(runs):
            for ni, n in enumerate(run):
                bx, by, bw, bh = (mp, cur, smo, scr) if right else (cur, mp, scr, smo)
                b = DiagramBox("diagram-node", bx, by, bw, bh, n.id,
                               n.group, levels[n.id])
                boxes.append(b)
                nb[n.id] = b
                cur += scr + (st.node_gap if ni < len(run) - 1 else 0)
            if run_i < len(runs) - 1:
                cur += run_gap
    gbs: list[DiagramBox] = []
    for g in spec.groups:
        mem = [nb[n.id] for n in spec.nodes if n.group == g.id]
        x0, y0 = min(b.x for b in mem), min(b.y for b in mem)
        x1, y1 = max(b.x + b.w for b in mem), max(b.y + b.h for b in mem)
        gx, gy = max(x, x0 - st.group_pad), max(y, y0 - st.group_pad - band)
        gx2, gy2 = min(x + width, x1 + st.group_pad), min(y + height, y1 + st.group_pad)
        gbs.append(DiagramBox("diagram-group", gx, gy, gx2 - gx,
                              gy2 - gy, group_id=g.id, level=levels[mem[0].node_id]))

    def bounds(key: int | str) -> tuple[float, float]:
        span = band + channel if has_groups else channel
        if key == "end":
            e = (x + width) if right else (y + height)
            return e - span, e
        if key == "start":
            return (x, x + span) if right else (y, y + channel)
        if key == "clo":
            return (y, y + channel) if right else (x, x + span)
        if key == "chi":
            return ((y + height - span, y + height) if right
                    else (x + width - span, x + width))
        i = int(key)
        e, nxt = slots[i] + cell, slots[i + 1]
        m = (st.group_pad if has_groups else 0) + st.line_px
        if right:
            lo, hi = e + m, nxt - m
        else:
            lo = e + m
            hi = nxt - m - (band if has_groups else 0)
        if lo > hi:
            lo = hi = (lo + hi) / 2
        return lo, hi

    def anchor(b: DiagramBox, end: bool) -> tuple[float, float]:
        if right:
            return (b.x + b.w if end else b.x, b.y + b.h / 2)
        return (b.y + b.h if end else b.y, b.x + b.w / 2)

    pos = {nid: i for layer in layer_ids for i, nid in enumerate(layer)}
    uses: dict[int | str, list[int]] = {}
    for ei, e in enumerate(spec.edges):
        ls, lt = rank[levels[e.source]], rank[levels[e.target]]
        s0, t0 = nb[e.source], nb[e.target]
        sc0 = s0.y + s0.h / 2 if right else s0.x + s0.w / 2
        tc0 = t0.y + t0.h / 2 if right else t0.x + t0.w / 2
        if ls == lt:
            ks: list[int | str] = (
                [ls if ls < cnt - 1 else "end"] if tc0 >= sc0
                else [ls - 1 if ls > 0 else "start"])
        elif lt > ls:
            ks = [ls] if lt == ls + 1 else [ls, lt - 1]
        else:
            ks = [lt] if lt == ls - 1 else [ls - 1, lt]
        if abs(lt - ls) > 1:
            ks.append("clo" if min(sc0, tc0) - cl <= chh - max(sc0, tc0) else "chi")
        for k in ks:
            uses.setdefault(k, []).append(ei)
    slot: dict[tuple[int, int | str], float] = {}
    for k, eis in uses.items():
        lo, hi = bounds(k)
        cnt_e = len(eis)
        for j, ei in enumerate(eis):
            slot[(ei, k)] = ((lo + hi) / 2 if cnt_e == 1
                             else lo + (hi - lo) * (j + 0.5) / cnt_e)

    segs: list[DiagramSegment] = []
    for ei, e in enumerate(spec.edges):
        s, t = nb[e.source], nb[e.target]
        ls, lt = rank[levels[e.source]], rank[levels[e.target]]
        se, sc = anchor(s, True)
        ss, _ = anchor(s, False)
        ts, tc = anchor(t, False)
        te, _ = anchor(t, True)
        pts: list[tuple[float, float]]
        if lt > ls:
            if lt == ls + 1:
                gk = slot[(ei, ls)]
                pts = [(se, sc), (gk, sc), (gk, tc), (ts, tc)]
            else:
                g1, g2 = slot[(ei, ls)], slot[(ei, lt - 1)]
                ck = "clo" if min(sc, tc) - cl <= chh - max(sc, tc) else "chi"
                ch = slot[(ei, ck)]
                pts = [(se, sc), (g1, sc), (g1, ch), (g2, ch), (g2, tc), (ts, tc)]
        elif lt < ls:
            if lt == ls - 1:
                gk = slot[(ei, lt)]
                pts = [(ss, sc), (gk, sc), (gk, tc), (te, tc)]
            else:
                g1, g2 = slot[(ei, ls - 1)], slot[(ei, lt)]
                ck = "clo" if min(sc, tc) - cl <= chh - max(sc, tc) else "chi"
                ch = slot[(ei, ck)]
                pts = [(ss, sc), (g1, sc), (g1, ch), (g2, ch), (g2, tc), (te, tc)]
        else:
            if (s.group_id == t.group_id and abs(pos[e.source] - pos[e.target]) == 1
                    and abs(sc - tc) > 0.01):
                m1 = s.x + s.w / 2 if right else s.y + s.h / 2
                m2 = t.x + t.w / 2 if right else t.y + t.h / 2
                lo1, hi1 = (s.y, s.y + s.h) if right else (s.x, s.x + s.w)
                lo2, hi2 = (t.y, t.y + t.h) if right else (t.x, t.x + t.w)
                pts = [(m1, hi1), (m2, lo2)] if tc > sc else [(m1, lo1), (m2, hi2)]
                if abs(m1 - m2) > 0.01:
                    pts = [pts[0], (pts[0][0], pts[1][1]), pts[1]]
            else:
                end = tc >= sc
                key: int | str = ((ls if ls < cnt - 1 else "end") if end
                                  else (ls - 1 if ls > 0 else "start"))
                gk = slot[(ei, key)]
                f1, f2 = (se, te) if end else (ss, ts)
                pts = [(f1, sc), (gk, sc), (gk, tc), (f2, tc)]
        xy = [(m, c) if right else (c, m) for m, c in _simplify(pts)]
        for i in range(1, len(xy)):
            (x1, y1), (x2, y2) = xy[i - 1], xy[i]
            if abs(x1 - x2) <= 0.01 and abs(y1 - y2) <= 0.01:
                continue
            segs.append(DiagramSegment(x1, y1, x2, y2,
                                       i == len(xy) - 1, ei))
    texts: list[DiagramText] = []
    for g, gb in zip(spec.groups, gbs, strict=True):
        if not g.label.strip():
            continue
        lw, lh = max(4.0, gb.w - 2 * channel), max(4.0, band - 2 * channel)
        min_px = _shrink_floor_px(st.group_px)
        lines, size = _fit_lines(g.label, lw, lh, st.group_px, min_px, 1.2, True)
        th = len(lines) * size * 1.2
        if th > lh + 0.51 or any(_width(line, size) > lw + 0.01 for line in lines):
            size = min_px
            lines = _clip_lines(g.label, lw, lh, size, 1.2)
            th = len(lines) * size * 1.2
        if (lines and th <= lh + 0.51
                and not any(_width(line, size) > lw + 0.01 for line in lines)):
            texts.append(DiagramText(gb.x + channel, gb.y + channel, lw, th,
                                     "\n".join(lines), "diagram-group-label", size,
                                     group_id=g.id))
    by_id = {n.id: n for n in spec.nodes}
    for b in boxes:
        texts.append(_fit_node(by_id[b.node_id], b, st))
    return DiagramLayout(spec.kind, direction, (x, y, width, height),
                         layer_ids, tuple(gbs + boxes), tuple(segs), tuple(texts))


def _num(value: object, field: str = "svg") -> float:
    if (not isinstance(value, (int, float)) or isinstance(value, bool)
            or not math.isfinite(float(value))):
        _fail("bad coord", field)
    return float(value)


def _fmt(value: object) -> str:
    return (f"{_num(value):.2f}".rstrip("0").rstrip(".")) or "0"


def _svg_text(t: DiagramText, st: DiagramStyle, pal: Mapping[str, str]) -> str:
    node_t = t.role == "diagram-node-label"
    color = pal["ink" if node_t else "accent"]
    lines = t.text.split("\n")
    step = t.size_px * (1.22 if node_t else 1.2)
    first = (t.y + t.h / 2 - (len(lines) - 1) * step / 2 if node_t else t.y + step / 2)
    font = _html.escape(st.fonts["display" if node_t else "mono"], quote=True)
    weight = int(st.weights["strong" if node_t else "label"])
    spans = "".join(
        f'<tspan x="{_fmt(t.x)}" y="{_fmt(first + i * step)}">'
        f"{_html.escape(line, quote=False)}</tspan>" for i, line in enumerate(lines))
    return (f'<text font-family="{font}" font-size="{t.size_px}" font-weight="{weight}" '
            f'fill="{color}" dominant-baseline="central" data-pptf-role="{t.role}">'
            f"{spans}</text>")


def layout_to_svg(layout: DiagramLayout, style: DiagramStyle) -> str:
    if not isinstance(layout, DiagramLayout) or not isinstance(style, DiagramStyle):
        _fail("bad layout/style", "layout")
    if (layout.kind not in DIAGRAM_KINDS
            or any(b.role not in ("diagram-node", "diagram-group") for b in layout.boxes)
            or any(t.role not in ("diagram-node-label", "diagram-group-label")
                   for t in layout.texts)):
        _fail("bad layout kind/role", "layout")
    for o in (*layout.boxes, *layout.segments, *layout.texts):
        for k in ("x", "y", "w", "h", "x1", "y1", "x2", "y2"):
            if hasattr(o, k):
                _num(getattr(o, k))
    for t in layout.texts:
        ensure_int(t.size_px, "layout.text.size_px", minimum=1)
        _check_label(t.text, "layout.text", 10000)
    if not isinstance(layout.bounds, (tuple, list)) or len(layout.bounds) != 4:
        _fail("bad bounds", "layout.bounds")
    x, y, w, h = layout.bounds
    pal = {k: "#" + normalize_hex_color(v, f"style.palette.{k}").lstrip("#")
           for k, v in style.palette.items()}
    lw = style.line_px
    mid = "pptf-arrow-" + hashlib.sha256(
        (repr(layout) + repr(sorted(pal.items()))).encode()).hexdigest()[:10]
    parts = [
        f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="{_fmt(x)} {_fmt(y)} {_fmt(w)} '
        f'{_fmt(h)}" data-pptf-diagram-kind="{layout.kind}">',
        f'<defs><marker id="{mid}" viewBox="0 0 10 10" refX="9" refY="5" '
        f'markerWidth="7" markerHeight="7" orient="auto-start-reverse">'
        f'<path d="M 0 0 L 10 5 L 0 10 z" fill="{pal["muted"]}"/></marker></defs>',
        f'<rect x="{_fmt(x)}" y="{_fmt(y)}" width="{_fmt(w)}" height="{_fmt(h)}" '
        f'fill="{pal["background"]}"/>',
    ]
    for b in layout.boxes:
        fill, stroke = (("none", pal["rule"]) if b.role == "diagram-group"
                        else (pal["surface"], pal["rule"]))
        parts.append(
            f'<rect x="{_fmt(b.x)}" y="{_fmt(b.y)}" width="{_fmt(b.w)}" '
            f'height="{_fmt(b.h)}" fill="{fill}" stroke="{stroke}" stroke-width="{lw}" '
            f'data-pptf-role="{b.role}"/>')
    for s in layout.segments:
        arrow = f' marker-end="url(#{mid})"' if s.arrow_end else ""
        parts.append(
            f'<line x1="{_fmt(s.x1)}" y1="{_fmt(s.y1)}" x2="{_fmt(s.x2)}" '
            f'y2="{_fmt(s.y2)}" stroke="{pal["muted"]}" stroke-width="{lw}"'
            f'{arrow} data-pptf-role="diagram-edge"/>')
    parts.extend(_svg_text(t, style, pal) for t in layout.texts)
    parts.append("</svg>")
    return "\n".join(parts)


__all__ = [
    "DIAGRAM_KINDS", "MAX_NODES",
    "DiagramBox", "DiagramEdge", "DiagramGroup", "DiagramLayout", "DiagramNode",
    "group_band_px", "min_layer_gap",
    "DiagramSegment", "DiagramSpec", "DiagramStyle", "DiagramText",
    "layout_diagram", "layout_to_svg",
]
