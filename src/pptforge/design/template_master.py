import math
import re
from collections.abc import Mapping
from typing import Any

from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.oxml.ns import qn

from pptforge.design.errors import DesignValidationError
from pptforge.design.tokens import normalize_hex_color

ROLES = ("cover", "section", "summary", "content")
_EMU = 914400.0
_MAP = {"bg1": "lt1", "tx1": "dk1", "bg2": "lt2", "tx2": "dk2"}
_KINDS = {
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


def _err(msg, field):
    return DesignValidationError(msg, field=field)


def _hex(v, field):
    if v is None:
        return None
    if not isinstance(v, str) or not v.strip():
        raise _err("bad color", field)
    return normalize_hex_color(v.strip(), field)


def _color(node, slots, lim):
    for c in node if node is not None else ():
        tag = str(c.tag).rsplit("}", 1)[-1]
        if tag not in ("srgbClr", "schemeClr", "sysClr"):
            continue
        if len(c):
            lim.append("color_transform_unsupported")
        raw = c.get("val") if tag == "srgbClr" else None
        if tag == "schemeClr":
            raw = slots.get(_MAP.get(c.get("val") or "", c.get("val") or ""))
        elif tag == "sysClr":
            raw = c.get("lastClr") or slots.get("dk1")
        if raw:
            try:
                return normalize_hex_color(str(raw).strip(), "master.color")
            except DesignValidationError:
                return None
        return None
    return None


def _box(s, wi, hi):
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


def _bg(el, slots, lim):
    c_sld = el.find(qn("p:cSld")) if el is not None else None
    bg = c_sld.find(qn("p:bg")) if c_sld is not None else None
    if bg is None:
        return None, None
    pr = bg.find(qn("p:bgPr"))
    if pr is not None:
        solid = pr.find(qn("a:solidFill"))
        if solid is not None:
            color = _color(solid, slots, lim)
            return (color, None) if color else (None, "background_style_unsupported")
        for tag, code in (("a:gradFill", "background_gradient_unsupported"),
                          ("a:blipFill", "background_image_unsupported")):
            if pr.find(qn(tag)) is not None:
                return None, code
        return None, "background_style_unsupported"
    if bg.find(qn("p:bgRef")) is not None:
        return None, "background_style_unsupported"
    return None, "background_style_unsupported"


def _cols(s, slots, lim):
    el = getattr(s, "_element", None)
    sp = el.find(qn("p:spPr")) if el is not None else None
    if sp is None:
        return None, None, 0.0, False
    ln = sp.find(qn("a:ln"))
    fill, line, width, dashed = _color(sp.find(qn("a:solidFill")), slots, lim), None, 0.0, False
    if ln is not None:
        line = _color(ln.find(qn("a:solidFill")), slots, lim)
        raw_w = ln.get("w")
        try:
            width = 0.75 if raw_w is None else max(0.0, round(float(raw_w) / 12700.0, 2))
        except (TypeError, ValueError):
            width = 0.75 if raw_w is None else 0.0
        d = ln.find(qn("a:prstDash"))
        dashed = d is not None and (d.get("val") or "solid") != "solid"
    return fill, line, width, dashed


def _kind(s):
    el = getattr(s, "_element", None)
    sp = el.find(qn("p:spPr")) if el is not None else None
    g = sp.find(qn("a:prstGeom")) if sp is not None else None
    return _KINDS.get((g.get("prst") if g is not None else "") or "")


def _logo(shapes, slots, wi, hi):
    try:
        items = list(shapes)
    except Exception:
        return None, None
    best = None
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
        rec_lims = ()
        if st == MSO_SHAPE_TYPE.PICTURE:
            if not ("logo" in name or corner or len(items) == 1):
                continue
            rec = {"kind": "placeholder", "x": x, "y": y, "w": w, "h": h}
            rec_lims = ("picture_logo_safe_degrade",)
        elif "logo" in name or "brand" in name or (corner and area <= 0.09):
            k = _kind(s)
            local_lim = []
            fill, line, width, dashed = _cols(s, slots, local_lim)
            rec_lims = tuple(local_lim)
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
            best = (area, rec, rec_lims)
    return (best[1], best[2]) if best else (None, ())


def _tc(el, slots, style, lim):
    try:
        node = el.find(qn("p:txStyles")).find(qn(f"p:{style}"))
    except Exception:
        node = None
    for d in node.iter(qn("a:solidFill")) if node is not None else ():
        color = _color(d, slots, lim)
        if color:
            return color
    return None


def _role(name):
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
    prs, theme_slots, wi, hi
) -> dict[str, Any]:
    res = default_master_blueprint()
    lim: list[str] = []
    slots = {str(k): str(v) for k, v in theme_slots.items() if isinstance(v, str)}
    try:
        master = list(prs.slide_masters)[0]
    except Exception:
        return res
    el = getattr(master, "_element", None)
    bg, bg_lim = _bg(el, slots, lim)
    if bg_lim:
        lim.append(bg_lim)
    res["background"] = bg
    logo, logo_lims = _logo(master.shapes, slots, wi, hi)
    lim.extend(logo_lims)
    res["logo"] = logo
    typo = {
        "title": _tc(el, slots, "titleStyle", lim) or slots.get("tx1") or slots.get("dk1"),
        "body": _tc(el, slots, "bodyStyle", lim) or slots.get("tx1") or slots.get("dk1"),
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
    for role in ROLES:
        if role not in choices:
            continue
        layout = choices[role][1]
        entry: dict[str, Any] = {}
        layout_bg, layout_bg_lim = _bg(getattr(layout, "_element", None), slots, lim)
        if layout_bg_lim:
            lim.append(layout_bg_lim)
        if layout_bg:
            entry["background"] = layout_bg
        layout_logo, layout_logo_lims = _logo(layout.shapes, slots, wi, hi)
        lim.extend(layout_logo_lims)
        if layout_logo:
            entry["logo"] = layout_logo
        if entry:
            res["roles"][role] = entry
    res["limitations"] = sorted(set(lim))
    return normalize_master_blueprint(res)


def _norm_logo(raw, field):
    if raw is None:
        return None
    if not isinstance(raw, Mapping):
        raise _err("bad logo", field)
    vals = []
    for k in ("x", "y", "w", "h"):
        v = raw.get(k)
        if isinstance(v, bool) or not isinstance(v, (int, float)) or not math.isfinite(float(v)):
            raise _err("bad logo box", field)
        vals.append(round(float(v), 4))
    x, y, w, h = vals
    if x < 0 or y < 0 or w <= 0 or h <= 0 or x + w > 1.0001 or y + h > 1.0001:
        raise _err("logo box oob", field)
    if raw.get("kind") == "placeholder":
        return {"kind": "placeholder", "x": x, "y": y, "w": w, "h": h}
    dashed = raw.get("dashed", False)
    if not isinstance(dashed, bool):
        raise _err("bad dashed", field)
    sk, wr = raw.get("shape_kind"), raw.get("line_width_pt", 0.0)
    if raw.get("kind") != "shape" or sk not in ("rect", "rounded_rect", "circle", "line"):
        raise _err("bad logo kind", field)
    if (
        isinstance(wr, bool)
        or not isinstance(wr, (int, float))
        or not math.isfinite(float(wr))
        or not 0 <= float(wr) <= 20
    ):
        raise _err("bad line width", field)
    return {
        "kind": "shape",
        "shape_kind": sk,
        "x": x,
        "y": y,
        "w": w,
        "h": h,
        "fill": _hex(raw.get("fill"), f"{field}.fill"),
        "line": _hex(raw.get("line"), f"{field}.line"),
        "line_width_pt": round(float(wr), 2),
        "dashed": dashed,
    }


def normalize_master_blueprint(data) -> dict[str, Any]:
    if data is None:
        return default_master_blueprint()
    if not isinstance(data, Mapping):
        raise _err("bad master", "master")
    version = data.get("schema_version", 1)
    if type(version) is not int or version != 1:
        raise _err("bad schema", "master.schema_version")
    unknown = set(data) - {
        "schema_version",
        "background",
        "logo",
        "typography",
        "roles",
        "limitations",
    }
    if unknown:
        raise _err(f"master 未知字段：{sorted(unknown)}", "master")
    res = default_master_blueprint()
    res["background"], res["logo"] = (
        _hex(data.get("background"), "master.background"),
        _norm_logo(data.get("logo"), "master.logo"),
    )
    tp = data.get("typography", {})
    if not isinstance(tp, Mapping):
        raise _err("bad typography", "master.typography")
    res["typography"] = {
        k: _hex(tp.get(k), f"master.typography.{k}")
        for k in ("title", "body", "emphasis")
        if _hex(tp.get(k), f"master.typography.{k}")
    }
    rs = data.get("roles", {})
    if not isinstance(rs, Mapping):
        raise _err("bad roles", "master.roles")
    for role, e in rs.items():
        if role not in ROLES or not isinstance(e, Mapping) or set(e) - {"background", "logo"}:
            raise _err("bad role", "master.roles")
        norm: dict[str, Any] = {}
        if bg := _hex(e.get("background"), f"master.roles.{role}.background"):
            norm["background"] = bg
        if logo := _norm_logo(e.get("logo"), f"master.roles.{role}.logo"):
            norm["logo"] = logo
        if norm:
            res["roles"][str(role)] = norm
    lim = data.get("limitations", [])
    if not isinstance(lim, (list, tuple)):
        raise _err("bad limitations", "master.limitations")
    safe = set()
    for item in lim:
        if not isinstance(item, str):
            continue
        token = re.sub(r"[^a-z0-9_:=.-]", "_", item.strip().lower())[:64].strip("_")
        if token:
            safe.add(token)
    res["limitations"] = sorted(safe)
    return res
