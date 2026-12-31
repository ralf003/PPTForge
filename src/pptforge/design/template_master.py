"""AESTH-013 最小切片：模板背景、Logo 形状/占位与标题/正文/强调色提取。"""

from __future__ import annotations

import math
from collections.abc import Mapping
from typing import Any

from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.oxml.ns import qn

from pptforge.design.errors import DesignValidationError
from pptforge.design.tokens import normalize_hex_color

MASTER_SCHEMA_VERSION = 1
MASTER_ROLES = ("cover", "section", "summary", "content")
_EMU = 914400.0
_MAP = {"bg1": "lt1", "tx1": "dk1", "bg2": "lt2", "tx2": "dk2"}
_KIND = {
    "rect": "rect",
    "roundRect": "rounded_rect",
    "ellipse": "circle",
    "line": "line",
    "straightConnector1": "line",
}


def default_master_blueprint() -> dict[str, Any]:
    return {
        "schema_version": 1,
        "background": None,
        "logo": None,
        "typography": {},
        "roles": {},
        "limitations": [],
    }


def _loc(tag: Any) -> str:
    return str(tag).rsplit("}", 1)[-1]


def _hex(v: Any, f: str) -> str | None:
    if v is None:
        return None
    if not isinstance(v, str) or not v.strip():
        raise DesignValidationError("颜色必须为空或十六进制", field=f)
    return normalize_hex_color(v.strip(), field=f)


def _box(s: Any, wi: float, hi: float) -> tuple[float, float, float, float] | None:
    try:
        left, top, w, h = (float(v) for v in (s.left, s.top, s.width, s.height))
    except (TypeError, ValueError, OverflowError):
        return None
    if not all(math.isfinite(v) for v in (left, top, w, h)):
        return None
    cw, ch = wi * _EMU, hi * _EMU
    x, y = max(0.0, min(left / cw, 1.0)), max(0.0, min(top / ch, 1.0))
    ww, hh = min(max(0.0, w / cw), 1.0 - x), min(max(0.0, h / ch), 1.0 - y)
    return (
        (round(x, 4), round(y, 4), round(ww, 4), round(hh, 4))
        if ww >= 0.01 and hh >= 0.01
        else None
    )


def _clr(node: Any, slots: Mapping[str, str]) -> str | None:
    if node is None:
        return None
    for c in node:
        n, raw = _loc(c.tag), None
        if n == "srgbClr":
            raw = c.get("val")
        elif n == "schemeClr":
            raw = slots.get(_MAP.get(c.get("val") or "", c.get("val") or ""))
        elif n == "sysClr":
            raw = c.get("lastClr") or slots.get("dk1")
        if raw:
            try:
                return normalize_hex_color(str(raw).strip(), "master.color")
            except DesignValidationError:
                return None
    return None


def _bg(el: Any, slots: Mapping[str, str], lim: list[str]) -> str | None:
    try:
        bg = next(el.iter(qn("p:bg")), None)
    except Exception:
        return None
    pr = bg.find(qn("p:bgPr")) if bg is not None else None
    if pr is None:
        return None
    if pr.find(qn("a:blipFill")) is not None:
        lim.append("background_image_unsupported")
        return None
    return _clr(pr.find(qn("a:solidFill")), slots)


def _cols(s: Any, slots: Mapping[str, str]) -> tuple[str | None, str | None, float, bool]:
    el = getattr(s, "_element", None)
    sp = el.find(qn("p:spPr")) if el is not None else None
    if sp is None:
        return None, None, 0.0, False
    ln = sp.find(qn("a:ln"))
    fill, line, width, dashed = _clr(sp.find(qn("a:solidFill")), slots), None, 0.0, False
    if ln is not None:
        line = _clr(ln.find(qn("a:solidFill")), slots)
        try:
            width = max(0.0, round(float(ln.get("w", "0")) / 12700.0, 2))
        except (TypeError, ValueError):
            width = 0.0
        d = ln.find(qn("a:prstDash"))
        dashed = d is not None and (d.get("val") or "solid") != "solid"
    return fill, line, width, dashed


def _kind(s: Any) -> str | None:
    el = getattr(s, "_element", None)
    sp = el.find(qn("p:spPr")) if el is not None else None
    g = sp.find(qn("a:prstGeom")) if sp is not None else None
    return _KIND.get((g.get("prst") if g is not None else "") or "")


def _logo(
    shapes: Any, slots: Mapping[str, str], wi: float, hi: float, lim: list[str]
) -> dict[str, Any] | None:
    try:
        items = list(shapes)
    except Exception:
        return None
    best: tuple[float, dict[str, Any]] | None = None
    for s in items:
        try:
            if bool(getattr(s, "is_placeholder", False)):
                continue
            st = s.shape_type
        except Exception:
            continue
        bx = _box(s, wi, hi)
        if bx is None:
            continue
        x, y, w, h = bx
        area = w * h
        if area > 0.25:
            continue
        name = str(getattr(s, "name", "")).casefold()
        corner = (x <= 0.12 or x + w >= 0.88) and (y <= 0.15 or y + h >= 0.85)
        if st == MSO_SHAPE_TYPE.PICTURE:
            if not ("logo" in name or corner or len(items) == 1):
                continue
            rec: dict[str, Any] = {"kind": "placeholder", "x": x, "y": y, "w": w, "h": h}
            lim.append("picture_logo_safe_degrade")
        elif "logo" in name or "brand" in name or (corner and area <= 0.09):
            k = _kind(s)
            fill, line, width, dashed = _cols(s, slots)
            if k is None or (fill is None and line is None):
                continue
            rec = {
                "kind": "shape",
                "shape_kind": k,
                "x": x,
                "y": y,
                "w": w,
                "h": h,
                "fill": fill,
                "line": line,
                "line_width_pt": width,
                "dashed": dashed,
            }
        else:
            continue
        if best is None or area < best[0]:
            best = (area, rec)
    return best[1] if best else None


def _tc(el: Any, slots: Mapping[str, str], style: str) -> str | None:
    try:
        node = el.find(qn("p:txStyles")).find(qn(f"p:{style}"))
    except Exception:
        node = None
    if node is not None:
        for d in node.iter(qn("a:solidFill")):
            c = _clr(d, slots)
            if c:
                return c
    return None


def _role(name: str) -> tuple[str, int] | None:
    t = " ".join((name or "").casefold().split())
    if "title slide" in t or "cover" in t or "封面" in t:
        return "cover", 0
    if "section header" in t or "section" in t or "章节" in t or "分隔" in t:
        return "section", 0
    if any(w in t for w in ("summary", "conclusion", "总结", "结论")):
        return "summary", 0
    if "title and content" in t or "正文" in t:
        return "content", 0
    if "title only" in t:
        return "content", 1
    if "blank" in t or "空白" in t:
        return "content", 2
    if "content" in t or "内容" in t:
        return "content", 3
    return None


def extract_master_blueprint(
    prs: Any, theme_slots: Mapping[str, str], wi: float, hi: float
) -> dict[str, Any]:
    res = default_master_blueprint()
    lim: list[str] = []
    slots = {str(k): str(v) for k, v in theme_slots.items() if isinstance(v, str)}
    try:
        master = list(prs.slide_masters)[0]
    except Exception:
        return res
    el = getattr(master, "_element", None)
    res["background"] = _bg(el, slots, lim)
    res["logo"] = _logo(master.shapes, slots, wi, hi, lim)
    typo = {
        "title": _tc(el, slots, "titleStyle") or slots.get("tx1") or slots.get("dk1"),
        "body": _tc(el, slots, "bodyStyle") or slots.get("tx1") or slots.get("dk1"),
        "emphasis": slots.get("accent1"),
    }
    res["typography"] = {k: _hex(v, f"master.typography.{k}") for k, v in typo.items() if v}
    choices: dict[str, tuple[int, Any]] = {}
    try:
        for layout in master.slide_layouts:
            cls = _role(str(getattr(layout, "name", "")))
            if cls and (cls[0] not in choices or cls[1] < choices[cls[0]][0]):
                choices[cls[0]] = (cls[1], layout)
    except Exception:
        pass
    for role in MASTER_ROLES:
        if role not in choices:
            continue
        layout = choices[role][1]
        entry: dict[str, Any] = {}
        bg, logo = (
            _bg(getattr(layout, "_element", None), slots, lim),
            _logo(layout.shapes, slots, wi, hi, lim),
        )
        if bg:
            entry["background"] = bg
        if logo:
            entry["logo"] = logo
        if entry:
            res["roles"][role] = entry
    res["limitations"] = sorted(set(lim))
    return normalize_master_blueprint(res)


def _norm_logo(raw: Any, f: str) -> dict[str, Any] | None:
    if raw is None:
        return None
    if not isinstance(raw, Mapping):
        raise DesignValidationError("master.logo 必须是映射或空", field=f)
    vals: list[float] = []
    for k in ("x", "y", "w", "h"):
        v = raw.get(k)
        if isinstance(v, bool) or not isinstance(v, (int, float)) or not math.isfinite(float(v)):
            raise DesignValidationError("master.logo 坐标非法", field=f)
        vals.append(round(float(v), 4))
    x, y, w, h = vals
    if x < 0 or y < 0 or w <= 0 or h <= 0 or x + w > 1.0001 or y + h > 1.0001:
        raise DesignValidationError("master.logo 坐标越界", field=f)
    kind = raw.get("kind")
    if kind == "placeholder":
        return {"kind": "placeholder", "x": x, "y": y, "w": w, "h": h}
    sk = raw.get("shape_kind")
    if kind != "shape" or sk not in ("rect", "rounded_rect", "circle", "line"):
        raise DesignValidationError("master.logo kind/shape_kind 非法", field=f)
    wr = raw.get("line_width_pt", 0.0)
    if (
        isinstance(wr, bool)
        or not isinstance(wr, (int, float))
        or not math.isfinite(float(wr))
        or not 0 <= float(wr) <= 20
    ):
        raise DesignValidationError("master.logo line_width_pt 非法", field=f)
    return {
        "kind": "shape",
        "shape_kind": sk,
        "x": x,
        "y": y,
        "w": w,
        "h": h,
        "fill": _hex(raw.get("fill"), f"{f}.fill"),
        "line": _hex(raw.get("line"), f"{f}.line"),
        "line_width_pt": round(float(wr), 2),
        "dashed": bool(raw.get("dashed", False)),
    }


def normalize_master_blueprint(data: Any) -> dict[str, Any]:
    if data is None:
        return default_master_blueprint()
    if not isinstance(data, Mapping):
        raise DesignValidationError("master 必须是映射", field="master")
    if data.get("schema_version", 1) != 1:
        raise DesignValidationError("不支持的 master schema_version", field="master.schema_version")
    unknown = set(data) - {
        "schema_version",
        "background",
        "logo",
        "typography",
        "roles",
        "limitations",
    }
    if unknown:
        raise DesignValidationError(f"master 未知字段：{sorted(unknown)}", field="master")
    res = default_master_blueprint()
    res["background"], res["logo"] = (
        _hex(data.get("background"), "master.background"),
        _norm_logo(data.get("logo"), "master.logo"),
    )
    tp = data.get("typography", {})
    if not isinstance(tp, Mapping):
        raise DesignValidationError("master.typography 必须是映射", field="master.typography")
    res["typography"] = {
        k: _hex(tp.get(k), f"master.typography.{k}")
        for k in ("title", "body", "emphasis")
        if _hex(tp.get(k), f"master.typography.{k}")
    }
    rs = data.get("roles", {})
    if not isinstance(rs, Mapping):
        raise DesignValidationError("master.roles 必须是映射", field="master.roles")
    for role, e in rs.items():
        if (
            role not in MASTER_ROLES
            or not isinstance(e, Mapping)
            or set(e) - {"background", "logo"}
        ):
            raise DesignValidationError("master.roles 条目非法", field="master.roles")
        norm: dict[str, Any] = {}
        bg, logo = (
            _hex(e.get("background"), f"master.roles.{role}.background"),
            _norm_logo(e.get("logo"), f"master.roles.{role}.logo"),
        )
        if bg:
            norm["background"] = bg
        if logo:
            norm["logo"] = logo
        if norm:
            res["roles"][str(role)] = norm
    lim = data.get("limitations", [])
    if not isinstance(lim, (list, tuple)):
        raise DesignValidationError("master.limitations 必须是数组", field="master.limitations")
    res["limitations"] = sorted({str(x) for x in lim if isinstance(x, str) and x})
    return res


__all__ = [
    "MASTER_SCHEMA_VERSION",
    "MASTER_ROLES",
    "default_master_blueprint",
    "extract_master_blueprint",
    "normalize_master_blueprint",
]
