# -*- coding: utf-8 -*-
"""Draw a Seed43 detail SVG on a tool window's canvas, and put the tool's
input boxes and callouts where the SVG says.

The SVG is the drawing; the tool adds only what varies: layers named IF_<field>_<value>
or IFNOT_<field> show when the field has that value, BOXES rectangles hold the
key of an input box, TAGS rectangles the key of a callout. See the layer rules
in the detail kit (work\\details\\svgkit.py). Only line, polyline, polygon,
circle, path (M L Q) and text are read.
"""
import math
import re
import xml.etree.ElementTree as ET

import clr
clr.AddReference("PresentationFramework")
clr.AddReference("PresentationCore")

from System.Windows import Point, Visibility
from System.Windows.Controls import Canvas
from System.Windows.Media import PointCollection
from System.Windows.Shapes import Polygon

from Snippets import _wall_window as ww

__all__ = ["draw_detail", "detail_size"]

# ── CONSTANTS ───────────────────────────────────────────────────────────────

NS = "{http://www.w3.org/2000/svg}"
INKS = {"BARS-ORANGE": ww.INK_A, "BARS-BLUE": ww.INK_B, "BARS-GREEN": ww.INK_C, "BARS-MAGENTA": ww.INK_D,
        "BARS-WHITE": ww.INK_LINK, "BARS-TEAL": ww.INK_MESH}
BAR_MIN_W = 2.5
_cache = {}


# ── HELPERS (private to this file) ──────────────────────────────────────────

def _numbers(s):
    return [float(v) for v in re.findall(r"-?\d+\.?\d*", s)]


def _flatten(d, steps=8):
    toks = re.findall(r"[MLQZ]|-?\d+\.?\d*", d)
    pts, i, cmd = [], 0, None
    while i < len(toks):
        if toks[i] in "MLQZ":
            cmd = toks[i]
            i += 1
        elif cmd in ("M", "L"):
            pts.append((float(toks[i]), float(toks[i + 1])))
            i += 2
        elif cmd == "Q":
            cx, cy, x, y = [float(t) for t in toks[i:i + 4]]
            x0, y0 = pts[-1]
            for n in range(1, steps + 1):
                t = n / float(steps)
                pts.append(((1 - t) ** 2 * x0 + 2 * (1 - t) * t * cx + t * t * x,
                            (1 - t) ** 2 * y0 + 2 * (1 - t) * t * cy + t * t * y))
            i += 4
        else:
            i += 1
    return pts


def _load(path):
    """[(layer, kind, data)] and (w, h); read once per file and timestamp."""
    import os
    stamp = os.path.getmtime(path)
    hit = _cache.get(path)
    if hit and hit[0] == stamp:
        return hit[1], hit[2]
    root = ET.parse(path).getroot()
    items = []
    for g in root.iter(NS + "g"):
        layer = g.get("id")
        for el in g:
            tag = el.tag.replace(NS, "")
            w = float(el.get("stroke-width", "1"))
            if tag == "line":
                items.append((layer, "poly", {"pts": [(float(el.get("x1")), float(el.get("y1"))),
                                                      (float(el.get("x2")), float(el.get("y2")))], "w": w, "closed": False}))
            elif tag in ("polyline", "polygon"):
                nums = _numbers(el.get("points"))
                items.append((layer, "poly", {"pts": list(zip(nums[0::2], nums[1::2])), "w": w,
                                              "closed": tag == "polygon"}))
            elif tag == "path":
                items.append((layer, "poly", {"pts": _flatten(el.get("d")), "w": w, "closed": False}))
            elif tag == "circle":
                items.append((layer, "circle", {"c": (float(el.get("cx")), float(el.get("cy"))),
                                                "r": float(el.get("r"))}))
            elif tag == "text":
                m = re.search(r"rotate\(([-\d.]+)", el.get("transform", ""))
                items.append((layer, "text", {"p": (float(el.get("x")), float(el.get("y"))),
                                              "size": float(el.get("font-size")),
                                              "rot": float(m.group(1)) if m else 0.0, "s": el.text or ""}))
    size = (float(root.get("width")), float(root.get("height")))
    _cache[path] = (stamp, items, size)
    return items, size


def _truthy(v):
    if isinstance(v, bool):
        return v
    return v not in (None, u"", u"0", 0)


def _shown(name, opts):
    """Does the layer's condition hold for the tool's current values?
    IF_<field> (switch on), IF_<field>_<value>, IFNOT_<field>, IFNOT_<field>_<value>."""
    base = name.split("__")[0]
    negate = base.startswith("IFNOT_")
    if not (negate or base.startswith("IF_")):
        return True
    rest = base[6:] if negate else base[3:]
    result = False
    for field in sorted(opts, key=len, reverse=True):
        if rest == field:
            result = _truthy(opts[field])
            break
        if rest.startswith(field + "_"):
            result = unicode(opts[field]) == rest[len(field) + 1:]
            break
    return (not result) if negate else result


def _role(name):
    return name.split("__")[-1] if "__" in name else (name if not name.startswith("IF") else "DIMS")


# ── PUBLIC ──────────────────────────────────────────────────────────────────

def detail_size(path):
    return _load(path)[1]


def draw_detail(window, canvas, path, opts, scale=1.0, ox=0.0, oy=0.0):
    """Draw the SVG at `path` on `canvas` (cleared first by the caller) and
    place the window's boxes and callouts. `opts` is the tool's current
    values by field key."""
    items, _size = _load(path)
    ink = window.TryFindResource("BrushTextPrimary")

    def P(p):
        return (ox + p[0] * scale, oy + p[1] * scale)
    boxes, tags, texts = [], [], []
    for layer, kind, d in items:
        if not _shown(layer, opts):
            continue
        role = _role(layer)
        if role in ("BOXES", "TAGS"):
            (boxes if role == "BOXES" else tags).append((kind, d))
            continue
        bar = INKS.get(role)
        if kind == "poly":
            pts = [P(p) for p in d["pts"]]
            if role in ("CONCRETE", "OPENING"):
                g = Polygon()
                g.Points = PointCollection([Point(x, y) for x, y in pts])
                g.Fill = ww.CONCRETE if role == "CONCRETE" else ww.OPENING
                g.Stroke = ww.OUTLINE
                g.StrokeThickness = 1.2
                canvas.Children.Add(g)
            elif bar is not None and d["w"] >= BAR_MIN_W and not d["closed"]:
                ww.bar_path(canvas, bar, pts, d["w"] * scale, 0.0)
            elif d["closed"]:
                g = Polygon()
                g.Points = PointCollection([Point(x, y) for x, y in pts])
                g.Fill = bar or ink
                canvas.Children.Add(g)
            else:
                brush = bar or ink
                for a, b in zip(pts, pts[1:]):
                    ww.line(canvas, brush, a[0], a[1], b[0], b[1], max(0.6, d["w"] * scale))
        elif kind == "circle":
            x, y = P(d["c"])
            if bar is not None:
                ww.bar_dot(canvas, bar, x, y, d["r"] * 2.0 * scale)
            else:
                ww.dot(canvas, ink, x, y, d["r"] * 2.0 * scale)
        else:
            x, y = P(d["p"])
            ww.label(canvas, d["s"], x, y - d["size"] * scale, ink, d["size"] * scale)
    _place(window, canvas, boxes, tags, scale, ox, oy)


def _rects(items):
    """[[key, cx, cy, angle, w, h, [left, top]]] for each 4 point rectangle with a key text in it."""
    polys, texts = [], []
    for k, d in items:
        if k == "poly" and d["closed"] and len(d["pts"]) == 4:
            polys.append(d)
        elif k == "text":
            texts.append(d)
    out = []
    for pl in polys:
        pts = pl["pts"]
        left = min(pt[0] for pt in pts)
        right = max(pt[0] for pt in pts)
        top = min(pt[1] for pt in pts)
        bottom = max(pt[1] for pt in pts)
        found = None
        best = 1e9
        for t in texts:
            tx, ty = t["p"]
            gap = math.hypot(tx - (left + right) / 2.0, ty - (top + bottom) / 2.0)
            if gap < best and gap < 120.0:
                best, found = gap, t["s"].strip()
        if not found:
            continue
        dx, dy = pts[1][0] - pts[0][0], pts[1][1] - pts[0][1]
        ex, ey = pts[3][0] - pts[0][0], pts[3][1] - pts[0][1]
        out.append([found, (left + right) / 2.0, (top + bottom) / 2.0, math.degrees(math.atan2(dy, dx)),
                    math.hypot(dx, dy), math.hypot(ex, ey), [left, top]])
    return out


def _place(window, canvas, boxes, tags, scale, ox, oy):
    """Input boxes and callouts on the rectangles the SVG holds."""
    for key, cx, cy, ang, _w, _h, _tl in _rects(boxes):
        if key in window._editors:
            window.place_editor(key, ox + cx * scale, oy + cy * scale, ang)
    for key, cx, cy, _ang, _w, ht, tl in _rects(tags):
        if key in window._callouts:
            window.callout_at(key, canvas, ox + tl[0] * scale, oy + (tl[1] + ht / 2.0) * scale)
