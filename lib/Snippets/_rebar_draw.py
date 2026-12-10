# -*- coding: utf-8 -*-
"""The drawings of the all-hosts reinforcement window, as plain shapes.

Each host gives a list of views: (title, width, height, [shape, ...]). A shape
is a tuple the window turns into a WPF Canvas element:
    ("rect", x, y, w, h, stroke, fill, dashed)
    ("line", x1, y1, x2, y2, colour, thickness, is_dimension)
    ("circle", x, y, r, fill)
    ("poly", [(x, y), ...], colour, thickness)
    ("text", x, y, string, anchor, rotated)
Pure Python (no Revit, no WPF); the values come from _rebar_spec.
"""
from __future__ import division

import math
import os.path as op
import sys

from Snippets import _rebar_spec as sp
from Snippets import _stair_calc as sc

__all__ = ["draw_host", "draw_all"]

# ── CONSTANTS ───────────────────────────────────────────────────────────────

LINE = u"#8a93a0"           # concrete outline
DIM = u"#9a9a9a"
INK = u"#c9ced6"
FILL = u"#222831"
FILL_WALL = u"#262d38"
CUTFILL = u"#161b22"


# ── HELPERS (private to this file) ──────────────────────────────────────────

def _fit(w, h, bw, bh):
    return min(bw / float(w), bh / float(h))


def _w(v, base):
    """A bar's line width: the bar size / 10 (in preview pixels); base is only used when there is no size."""
    d = sp.dia(v)
    return base if d <= 0 else max(0.6, d / 10.0)


def _r(v, base):
    """A bar's dot radius: the bar size / 5 (in preview pixels)."""
    d = sp.dia(v)
    return base if d <= 0 else max(1.2, d / 5.0)


class _Shapes(list):
    """The shapes of one view; .nm maps a shape's index to its bar group (for exports)."""
    nm = None


class _Pic(object):
    """One view being drawn: the shapes, and the bar segments the tag
    leaders attach to."""

    def __init__(self):
        self.s = _Shapes()
        self.s.nm = {}              # shape index -> the bar group it belongs to
        self.sg = {}

    def rect(self, x, y, w, h, stroke=LINE, fill=None, dash=False):
        self.s.append(("rect", x, y, w, h, stroke, fill, dash))

    def line(self, a, b, c, d, col, w=1.5, dim=False):
        self.s.append(("line", a, b, c, d, col, w, dim))

    def circ(self, x, y, r, fill):
        self.s.append(("circle", x, y, r, fill))

    def fpoly(self, pts, stroke, fill):
        self.s.append(("fpoly", pts, stroke, fill))

    def poly(self, pts, col, w):
        self.s.append(("poly", pts, col, w))

    def text(self, x, y, t, anchor=u"middle", rot=False):
        self.s.append(("text", x, y, u"%s" % t, anchor, rot))

    def bl(self, name, a, b, c, d, col, w):
        self.sg.setdefault(name, []).append((a, b, c, d))
        self.line(a, b, c, d, col, w)
        self.s.nm[len(self.s) - 1] = name

    def pt(self, name, x, y, r, fill):
        self.sg.setdefault(name, []).append((x, y, x, y))
        self.circ(x, y, r, fill)
        self.s.nm[len(self.s) - 1] = name

    def dim_h(self, x1, x2, y, t):
        self.line(x1, y, x2, y, DIM, 1, True)
        self.line(x1, y - 3, x1, y + 3, DIM, 1, True)
        self.line(x2, y - 3, x2, y + 3, DIM, 1, True)
        self.text((x1 + x2) / 2.0, y - 4, t)

    def dim_v(self, x, y1, y2, t):
        self.line(x, y1, x, y2, DIM, 1, True)
        self.line(x - 3, y1, x + 3, y1, DIM, 1, True)
        self.line(x - 3, y2, x + 3, y2, DIM, 1, True)
        self.text(x - 5, (y1 + y2) / 2.0, t, u"middle", True)

    def layout_dims(self, side, items, x0, y0):
        """Stack dimension lines in rows so their text never overlaps.
        items: dicts a, b, t, v."""
        tw = lambda t: len(u"%s" % t) * 5 + 8
        ext = []
        for d in items:
            lo, hi = min(d["a"], d["b"]), max(d["a"], d["b"])
            c = (lo + hi) / 2.0
            w = tw(d["t"])
            ext.append((min(lo, c - w / 2.0), max(hi, c + w / 2.0), d))
        ext.sort(key=lambda e: e[2]["v"])
        rows, min_row = [], 0
        for e in ext:
            r = min_row
            while True:
                while len(rows) <= r:
                    rows.append([])
                clash = False
                for o in rows[r]:
                    if not (e[1] < o[0] or e[0] > o[1]):
                        clash = True
                        break
                if not clash:
                    break
                r += 1
            rows[r].append(e)
            min_row = r
            off = 14 + 20 * r
            d = e[2]
            if side == "top":
                self.dim_h(d["a"], d["b"], y0 - off, d["t"])
            else:
                self.dim_v(x0 - off, d["a"], d["b"], d["t"])

    def tag(self, name, tx, ty, t, anchor=u"start"):
        """A leader from the nearest bar segment of `name` out to the text,
        run through the gap between the crossing bars where there is one."""
        segs = self.sg.get(name, [])
        best, bd = None, 1e9
        for g in segs:
            h = abs(g[1] - g[3]) < 0.01 and abs(g[0] - g[2]) > 0.01
            v = abs(g[0] - g[2]) < 0.01 and abs(g[1] - g[3]) > 0.01
            if h:
                px, py = max(min(g[0], g[2]), min(max(g[0], g[2]), tx)), g[1]
            elif v:
                px, py = g[0], max(min(g[1], g[3]), min(max(g[1], g[3]), ty))
            else:
                px, py = g[0], g[1]
            d = abs(px - tx) + abs(py - ty)
            if d < bd:
                bd, best = d, (px, py, "h" if h else ("v" if v else "o"), g)
        ys, xs = [], []
        for n in CROSS.get(name, []):
            for g in self.sg.get(n, []):
                if abs(g[1] - g[3]) < 0.01 and abs(g[0] - g[2]) > 0.01:
                    ys.append(g[1])
                if abs(g[0] - g[2]) < 0.01 and abs(g[1] - g[3]) > 0.01:
                    xs.append(g[0])
        if best:
            px, py, kind, g = best
            if kind == "v":
                m = _gap_mid(ys, min(g[1], g[3]), max(g[1], g[3]), ty)
                if m is not None:
                    py = ty = m
                self.line(px, py, tx, py, INK, 1, True)
                if abs(py - ty) > 0.01:
                    self.line(tx, py, tx, ty, INK, 1, True)
            elif kind == "h":
                m2 = _gap_mid(xs, min(g[0], g[2]), max(g[0], g[2]), tx)
                if m2 is not None:
                    px = m2
                self.line(px, py, px, ty, INK, 1, True)
                self.line(px, ty, tx, ty, INK, 1, True)
            else:
                self.line(px, py, tx, py, INK, 1, True)
                self.line(tx, py, tx, ty, INK, 1, True)
            self.circ(px, py, 2, INK)
        self.text(tx + (-3 if anchor == u"end" else 3), ty + 4, t, anchor)


CROSS = {"pa": ["pb"], "pb": ["pa"], "wv": ["wh"], "wh": ["wv"], "wo": ["wh", "wv"], "ws": ["wv"], "we": ["wv"], "wb": ["wv"], "wx": ["wv", "wh"], "wf": ["wv", "wh"], "bk": ["bv"], "be": ["bv"], "bc": ["bh"], "cm": ["ct"], "ct": ["cm"],
         "bt": ["bs"], "bb": ["bs"], "bs": ["bt", "bb"], "nv": ["nh"], "nh": ["nv"], "bv": ["bh"], "bh": ["bv"], "bl": ["bh", "bv"], "sm": ["sa"], "sa": ["sm"], "sv": ["sh"], "sh": ["sv"], "so": ["sh", "sv"]}


def _pspans(poly, pos, axis, lo, hi):
    """Where a line across a custom outline (polygon of (x, y), None = plain box lo..hi) is inside it:
    axis "x" gives the spans along y of the line at x = pos, axis "z" the spans along x at y = pos."""
    if not poly:
        return [(lo, hi)]
    i, j = (0, 1) if axis == u"x" else (1, 0)
    pos = pos + 1e-3
    cuts = []
    n = len(poly)
    for k in range(n):
        a, b = poly[k], poly[(k + 1) % n]
        if (a[i] <= pos < b[i]) or (b[i] <= pos < a[i]):
            cuts.append(a[j] + (pos - a[i]) * (b[j] - a[j]) / float(b[i] - a[i]))
    cuts.sort()
    return [(cuts[k], cuts[k + 1]) for k in range(0, len(cuts) - 1, 2) if cuts[k + 1] - cuts[k] > 1.0]


def _row_poly(r):
    """The stored shape of a cutout row while it still matches the row's box, else None."""
    pl = r.get("poly")
    if not pl:
        return None
    xs, ys = [q[0] for q in pl], [q[1] for q in pl]
    if (abs(min(xs) - r["x"]) < 2 and abs(min(ys) - r["y"]) < 2 and abs(max(xs) - r["x"] - r["w"]) < 2
            and abs(max(ys) - r["y"] - r["h"]) < 2):
        return pl
    return None


def _row_hits(rows, pos, axis):
    """Where a line at pos (axis "z": a row at y = pos, giving x ranges; "x": a column at x = pos,
    giving y ranges) runs through the cutouts, following their real shapes."""
    out = []
    for r in rows:
        pl = _row_poly(r)
        if axis == u"z":
            if r["y"] < pos < r["y"] + r["h"]:
                out.extend(_pspans(pl, pos, u"z", r["x"], r["x"] + r["w"]) if pl else [(r["x"], r["x"] + r["w"])])
        elif r["x"] < pos < r["x"] + r["w"]:
            out.extend(_pspans(pl, pos, u"x", r["y"], r["y"] + r["h"]) if pl else [(r["y"], r["y"] + r["h"])])
    return out


def _cut_shape(p, r, X, Y):
    """Draw a cutout as its real shape (or its box)."""
    pl = _row_poly(r)
    if pl:
        p.fpoly([(X(a), Y(b)) for a, b in pl], u"#ddd", CUTFILL)
        return True
    return False


def _clip(segs, spans, ce):
    """Pieces of segs that lie inside spans (each shrunk by the cover), pieces under 60 mm dropped."""
    out = []
    for a, b in segs:
        for lo, hi in spans:
            lo, hi = max(a, lo + ce), min(b, hi - ce)
            if hi - lo >= 60.0:
                out.append((lo, hi))
    return out


def _gap_mid(vals, lo, hi, target):
    u = []
    for v in vals:
        dup = False
        for w in u:
            if abs(w - v) <= 0.5:
                dup = True
                break
        if not dup:
            u.append(v)
    u.sort()
    m = []
    for i in range(len(u) - 1):
        c = (u[i] + u[i + 1]) / 2.0
        if lo <= c <= hi:
            m.append(c)
    if not m:
        return None
    b = m[0]
    for c in m:
        if abs(c - target) < abs(b - target):
            b = c
    return b


def _cut_seg(a, b, hits):
    segs = [(a, b)]
    for h in hits:
        n = []
        for s in segs:
            if h[1] <= s[0] or h[0] >= s[1]:
                n.append(s)
            else:
                if h[0] > s[0]:
                    n.append((s[0], h[0]))
                if h[1] < s[1]:
                    n.append((h[1], s[1]))
        segs = n
    return segs


def _ring_pts(m, bx, by, bw, bh):
    pts = []
    for i in range(m["nx"]):
        X = bx + bw * (0.5 if m["nx"] == 1 else i / float(m["nx"] - 1))
        pts.append((X, by))
        pts.append((X, by + bh))
    for j in range(1, m["ny"] - 1):
        Y = by + bh * j / float(m["ny"] - 1)
        pts.append((bx, Y))
        pts.append((bx + bw, Y))
    return pts


def _ml(mk, n, typ, spacing=None):
    return u"%s  %s%s%s" % (mk, n, typ, (u" @%s" % spacing) if spacing else u"")


def _mark(v, default):
    return v["mark"] if v.get("mark", u"0") != u"0" else default


def _spacing(xs):
    return int(round(xs[1] - xs[0])) if len(xs) > 1 else None


def _cover_view(w, h, c, nm):
    """The covers drawing: member outline, the bar line inside, a dimension to each side."""
    p = _Pic()
    s = _fit(w, h, 170, 100)
    W, Hh = w * s, h * s
    x0, y0 = (300 - W) / 2.0, (200 - Hh) / 2.0 + 8
    k = lambda v: max(v * s * 1.8, 6)
    p.rect(x0, y0, W, Hh, LINE, FILL)
    ix, iy = x0 + k(c["l"]), y0 + k(c["t"])
    iw, ih = W - k(c["l"]) - k(c["r"]), Hh - k(c["t"]) - k(c["b"])
    p.rect(ix, iy, iw, ih, u"#E0A030", None, True)
    for q in ((ix, iy), (ix + iw, iy), (ix, iy + ih), (ix + iw, iy + ih)):
        p.circ(q[0], q[1], 3, u"#c0392b")
    gold = u"#E0A030"
    p.line(x0 + W / 2, y0, x0 + W / 2, iy, gold, 2, True)
    p.line(x0 + W / 2, iy + ih, x0 + W / 2, y0 + Hh, gold, 2, True)
    p.line(x0, y0 + Hh / 2, ix, y0 + Hh / 2, gold, 2, True)
    p.line(ix + iw, y0 + Hh / 2, x0 + W, y0 + Hh / 2, gold, 2, True)
    p.text(x0 + W / 2, y0 - 6, u"%s %s" % (nm["t"], c["t"]))
    p.text(x0 + W / 2, y0 + Hh + 16, u"%s %s" % (nm["b"], c["b"]))
    p.text(x0 - 6, y0 + Hh / 2 + 4, u"%s %s" % (nm["l"], c["l"]), u"end")
    p.text(x0 + W + 6, y0 + Hh / 2 + 4, u"%s %s" % (nm["r"], c["r"]), u"start")
    return (u"Covers", 300, 200, p.s)


# ── HOSTS ───────────────────────────────────────────────────────────────────

def _pad(st):
    g, bx, by, tp, sb = st["Pad"]["geo"], st["Pad"]["bx"], st["Pad"]["by"], st["Pad"]["tp"], st["Pad"]["sb"]
    s = _fit(g["A"], g["B"], 200, 130)
    W, Hh = g["A"] * s, g["B"] * s
    x0, y0, c = 104, 66, g["cs"] * s
    p = _Pic()
    p.rect(x0, y0, W, Hh, LINE, FILL)
    ya = sp.pos(g["B"], g["cs"] + bx["off"], g["cs"] + bx["off"], bx)
    xb = sp.pos(g["A"], g["cs"] + by["off"], g["cs"] + by["off"], by)
    for y in ya:
        p.bl("pa", x0 + c, y0 + y * s, x0 + W - c, y0 + y * s, bx["col"], _w(bx, 2.5))
    for x in xb:
        p.bl("pb", x0 + x * s, y0 + c, x0 + x * s, y0 + Hh - c, by["col"], _w(by, 2.5))
    if tp["on"]:
        for y in sp.pos(g["B"], g["cs"], g["cs"], {"mode": u"Spacing", "sp": tp["sy"]}):
            p.line(x0 + c, y0 + y * s, x0 + W - c, y0 + y * s, tp["col"], _w(tp, 0.8))
        for x in sp.pos(g["A"], g["cs"], g["cs"], {"mode": u"Spacing", "sp": tp["sx"]}):
            p.line(x0 + x * s, y0 + c, x0 + x * s, y0 + Hh - c, tp["col"], _w(tp, 0.8))
    p.rect(x0 + (W - g["cw"] * s) / 2, y0 + (Hh - g["cd"] * s) / 2, g["cw"] * s, g["cd"] * s, u"#aaa", None)
    top = [{"a": x0, "b": x0 + W, "t": g["A"], "v": g["A"]}]
    if len(xb) > 1:
        top.append({"a": x0 + xb[0] * s, "b": x0 + xb[1] * s, "t": u"@%d" % round(xb[1] - xb[0]), "v": xb[1] - xb[0]})
    left = [{"a": y0, "b": y0 + Hh, "t": g["B"], "v": g["B"]}]
    if len(ya) > 1:
        left.append({"a": y0 + ya[0] * s, "b": y0 + ya[1] * s, "t": u"@%d" % round(ya[1] - ya[0]), "v": ya[1] - ya[0]})
    p.layout_dims("top", top, x0, y0)
    p.layout_dims("left", left, x0, y0)
    p.tag("pa", x0 + W + 34, y0 + ya[0] * s - 12 if ya else y0, _ml(_mark(bx, u"B1"), len(ya), bx["type"], _spacing(ya)))
    p.tag("pb", x0 + W + 34, y0 + Hh + 4, _ml(_mark(by, u"B2"), len(xb), by["type"], _spacing(xb)))
    plan = (u"Plan, bottom bars (%d along B, %d along A)" % (len(xb), len(ya)), 470, Hh + y0 + 24, p.s)

    H0 = max(900, sb["lap"] + 100)
    s2 = _fit(g["A"], g["D"] + H0, 200, 115)
    W2, D2 = g["A"] * s2, g["D"] * s2
    xx, yt = 104, 36
    yb = yt + H0 * s2
    cwp = g["cw"] * s2
    sx0 = xx + (W2 - cwp) / 2
    q = _Pic()
    q.rect(xx, yb, W2, D2, LINE, FILL)
    q.rect(sx0, yt, cwp, H0 * s2, u"#aaa", u"#2a2f38")
    by0 = yb + D2 - g["cb"] * s2
    up = 0 if bx["end"] == u"Straight" else min(26, bx["hl"] * s2)
    csx = max(g["cs"] * s2, 3)
    q.poly([(xx + csx, by0 - up), (xx + csx, by0), (xx + W2 - csx, by0), (xx + W2 - csx, by0 - up)], bx["col"], _w(bx, 3))
    n = min(sb["nx"], 8)
    for i in range(n):
        X = sx0 + 6 + (cwp - 12) * (0.5 if n == 1 else i / float(n - 1))
        ytop = yb - sb["lap"] * s2
        yend = yb + D2 * 0.6 if sb["foot"] == u"Straight" else by0 - 8
        q.bl("ps", X, ytop, X, yend, sb["col"], _w(sb, 2.5))
        if sb["foot"] == u"90° bend":
            q.line(X, yend, X + (-1 if i < n / 2.0 else 1) * min(sb["fl"] * s2, 30), yend, sb["col"], _w(sb, 2.5))
    if sb["ties"]:
        for t in range(min(sb["tq"], 6)):
            q.line(sx0 + 2, yb + 4 + t * (D2 / 9.0), sx0 + cwp - 2, yb + 4 + t * (D2 / 9.0), u"#1D9E75", 1.2)
    q.sg["pbs"] = [(xx + csx, by0, xx + W2 - csx, by0)]
    q.dim_v(xx - 62, yb, yb + D2, u"D %s" % g["D"])
    q.dim_v(xx - 14, by0, yb + D2, u"cb %s" % g["cb"])
    q.dim_h(xx, xx + csx, yb - 10, u"cs %s" % g["cs"])
    q.dim_v(sx0 - 12, yb - sb["lap"] * s2, yb, u"lap %s" % sb["lap"])
    q.tag("ps", xx + W2 + 30, yt + 14, _ml(u"S1", 2 * (sb["nx"] + sb["ny"]) - 4, sb["type"]))
    q.tag("pbs", xx + W2 + 30, by0 + 22, _ml(_mark(bx, u"B1"), u"", bx["type"]))
    sec = (u"Section, bars and starters", 470, H0 * s2 + D2 + yt + 30, q.s)
    cov = _cover_view(g["A"], g["D"], {"t": g["ct"], "b": g["cb"], "l": g["cs"], "r": g["cs"]},
                      {"t": u"Top", "b": u"Bottom", "l": u"Side", "r": u"Side"})
    return [plan, sec, cov]


def _col_bars(p, rect, m, x0, y0, W, Hh, cs, s, ce):
    xs = []
    if rect:
        for i in range(m["nx"]):
            xs.append(x0 + cs + 3 + (W - 2 * cs - 6) * (0.5 if m["nx"] == 1 else i / float(m["nx"] - 1)))
    else:
        for k in range(m["qty"]):
            x = x0 + W / 2 + (W / 2 - cs - 3) * math.cos(2 * math.pi * k / m["qty"])
            dup = False
            for w in xs:
                if abs(w - x) <= 1.5:
                    dup = True
            if not dup:
                xs.append(x)
    xs.sort()
    yt = y0 - m["pt"] * s if m["pt"] > 0 else y0 + ce * s
    yb = y0 + Hh + m["pb"] * s if m["pb"] > 0 else y0 + Hh - ce * s
    for x in xs:
        p.bl("cm", x, yt, x, yb, m["col"], _w(m, 3))


def _end_text(c):
    if not c["topOn"] and not c["botOn"]:
        return u""
    a = c["sT"] if c["topOn"] else None
    b = c["sB"] if c["botOn"] else None
    if a is not None and b is not None and a != b:
        return u"  ends @%s/%s" % (a, b)
    return u"  ends @%s" % (a if a is not None else b)


def _column(st):
    g, m, ti, ez, cb = st["Column"]["geo"], st["Column"]["mb"], st["Column"]["ti"], st["Column"]["ez"], st["Column"]["cb"]
    rect = g["shape"] == u"Rectangular"
    cw = g["W"] if rect else g["Dm"]
    cd = g["Dp"] if rect else g["Dm"]
    s = _fit(cw, g["H"], 60, 170)
    W, Hh = cw * s, g["H"] * s
    x0, y0 = 150, 50 + m["pt"] * s
    p = _Pic()
    p.rect(x0, y0, W, Hh, LINE, FILL)
    cs = g["cs"] * s
    z = []
    if g["shape"] == u"Spiral pile":
        pitch = max(4, ti["sp"] * s)
        yy = 0
        while yy < Hh:
            p.line(x0 + cs, y0 + yy, x0 + W - cs, y0 + min(yy + pitch / 2, Hh), ti["col"], _w(ti, 1.4))
            yy += pitch
        cap = u"Height %s, %d turns" % (g["H"], round(g["H"] / float(ti["sp"])))
    else:
        z = sp.tie_positions(g, ti, ez)
        for v in z:
            p.bl("ct", x0 + cs, y0 + v * s, x0 + W - cs, y0 + v * s, ti["col"], _w(ti, 1.4))
        cap = u"Height %s, %d ties" % (g["H"], len(z))
    _col_bars(p, rect, m, x0, y0, W, Hh, cs, s, g["ce"] * s)
    c = sp.ez_cfg(ez)
    ld = [{"a": y0, "b": y0 + Hh, "t": g["H"], "v": g["H"]}]
    if c["topOn"]:
        ld.append({"a": y0, "b": y0 + c["zT"] * s, "t": u"L sup %s" % c["zT"], "v": c["zT"]})
    if c["botOn"]:
        ld.append({"a": y0 + Hh - c["zB"] * s, "b": y0 + Hh, "t": u"L inf %s" % c["zB"], "v": c["zB"]})
    if m["pt"] > 0:
        ld.append({"a": y0 - m["pt"] * s, "b": y0, "t": u"proj %s" % m["pt"], "v": m["pt"]})
    if m["pb"] > 0:
        ld.append({"a": y0 + Hh, "b": y0 + Hh + m["pb"] * s, "t": u"proj %s" % m["pb"], "v": m["pb"]})
    zi = len(z) // 2
    if len(z) > 6:
        ld.append({"a": y0 + z[zi] * s, "b": y0 + z[zi + 1] * s, "t": u"@%d" % round(z[zi + 1] - z[zi]), "v": z[zi + 1] - z[zi]})
    if rect and len(z) > 3:
        if c["topOn"]:
            ld.append({"a": y0 + z[0] * s, "b": y0 + z[1] * s, "t": u"@%s" % c["sT"], "v": c["sT"]})
        if c["botOn"]:
            ld.append({"a": y0 + z[-2] * s, "b": y0 + z[-1] * s, "t": u"@%s" % c["sB"], "v": c["sB"]})
    p.layout_dims("top", [{"a": x0, "b": x0 + W, "t": cw, "v": cw}], x0, y0 - m["pt"] * s)
    p.layout_dims("left", ld, x0, y0)
    tot = 2 * (m["nx"] + m["ny"]) - 4 if rect else m["qty"]
    p.tag("cm", x0 + W + 30, y0 + Hh * 0.25 - 4, _ml(u"M1", tot, m["type"]))
    p.tag("ct", x0 + W + 30, y0 + Hh + 16 + m["pb"] * s,
          _ml(u"T1", u"", ti["type"], ti["sp"]) + (_end_text(c) if rect else u""))
    p.text(x0 + W / 2, y0 + Hh + 42 + m["pb"] * s, cap)
    elev = (u"Elevation", 400, Hh + y0 + 56 + m["pb"] * s, p.s)

    s2 = _fit(cw, cd, 100, 100)
    w2, d2 = cw * s2, cd * s2
    x2, y2 = 110, 50
    c2 = g["cs"] * s2
    q = _Pic()
    if rect:
        q.rect(x2, y2, w2, d2, LINE, FILL)
        q.rect(x2 + c2, y2 + c2, w2 - 2 * c2, d2 - 2 * c2, ti["col"], None)
        bx, by = x2 + c2 + 3, y2 + c2 + 3
        bw, bh = w2 - 2 * c2 - 6, d2 - 2 * c2 - 6
        for P in _ring_pts(m, bx, by, bw, bh):
            q.pt("cs", P[0], P[1], _r(m, 3.5), m["col"])
        q.sg["cst"] = [(x2 + c2, y2 + c2, x2 + w2 - c2, y2 + c2), (x2 + c2, y2 + d2 - c2, x2 + w2 - c2, y2 + d2 - c2),
                       (x2 + c2, y2 + c2, x2 + c2, y2 + d2 - c2), (x2 + w2 - c2, y2 + c2, x2 + w2 - c2, y2 + d2 - c2)]
        if cb["on"]:
            for P in ((bx, by), (bx + bw, by), (bx, by + bh), (bx + bw, by + bh)):
                q.circ(P[0], P[1], _r(cb, 5.5), cb["col"])
        if ti["cross"] and m["ny"] > 2:
            q.line(bx, by + bh / 2, bx + bw, by + bh / 2, ti["col"], _w(ti, 1))
        q.tag("cs", x2 + w2 + 30, y2 + 10, _ml(u"M1", tot, m["type"]))
        q.tag("cst", x2 + w2 + 30, y2 + d2 - 6, _ml(u"T1", u"", ti["type"], ti["sp"]))
    else:
        cx, cy, r = x2 + w2 / 2, y2 + d2 / 2, d2 / 2
        steps = 48
        outer = [(cx + r * math.cos(2 * math.pi * i / steps), cy + r * math.sin(2 * math.pi * i / steps)) for i in range(steps + 1)]
        inner = [(cx + (r - c2) * math.cos(2 * math.pi * i / steps), cy + (r - c2) * math.sin(2 * math.pi * i / steps)) for i in range(steps + 1)]
        q.poly(outer, LINE, 1)
        q.poly(inner, ti["col"], _w(ti, 1))
        for i in range(m["qty"]):
            a = 2 * math.pi * i / m["qty"]
            q.pt("cs", cx + (r - c2 - 3) * math.cos(a), cy + (r - c2 - 3) * math.sin(a), _r(m, 3.5), m["col"])
        q.tag("cs", x2 + w2 + 30, cy + 10, _ml(u"M1", tot, m["type"]))
    q.dim_h(x2, x2 + w2, y2 - 30, cw)
    q.dim_h(x2, x2 + max(c2, 4), y2 - 12, u"cs %s" % g["cs"])
    q.dim_v(x2 - 14, y2, y2 + d2, g["Dp"] if rect else g["Dm"])
    sect = (u"Section A-A", 400, d2 + y2 + 30, q.s)
    cov = _cover_view(cw, cd, {"t": g["cs"], "b": g["cs"], "l": g["cs"], "r": g["cs"]},
                      {"t": u"Side", "b": u"Side", "l": u"Side", "r": u"Side"})
    return [elev, sect, cov]


def _hook_geometry(st, scale):
    """The rotated top hook of the PC wall's vertical bars: (on, cos of its turn, radius in px,
    sin of its turn, radius in mm). Its half circle is centred on the horizontal bar beside the
    vertical one, so it turns by asin(offset / radius); the bend radius is taken as 3 diameters."""
    v, h = st["Wall"]["vb"], st["Wall"]["hb"]
    dv, dh = sp.dia(v), sp.dia(h)
    r = 3.0 * dv if dv else 30.0
    dy = (dv + dh) / 2.0
    sn = min(dy / r, 0.98)
    on = bool(v.get("hook") and v.get("on"))
    return on, math.sqrt(1.0 - sn * sn), max(r * scale, 3.0), sn, r


def _ducts(g, dd, rows, shape):
    """Where the Drossbach ducts go: [(x, z0, z1)] in mm along the wall, skipping openings and anything off the outline."""
    if not dd["on"]:
        return []
    out = []
    zs = []
    if dd["where"] in (u"Bottom edge", u"Both edges"):
        zs.append((0.0, float(dd["len"])))
    if dd["where"] in (u"Top edge", u"Both edges"):
        zs.append((g["Hw"] - float(dd["len"]), float(g["Hw"])))
    half = sp.duct_outside(dd) / 2.0
    for x in sp.pos(g["Lw"], dd["off"], dd["off"], {"mode": u"Spacing", "sp": dd["sp"]}):
        for z0, z1 in zs:
            if dd["skip"] and any(r["x"] - half < x < r["x"] + r["w"] + half and r["y"] < z1 and r["y"] + r["h"] > z0 for r in rows):
                continue
            if shape and not any(a <= z0 + 1.0 and b >= z1 - 1.0 for a, b in _pspans(shape, x, u"x", 0, g["Hw"])):
                continue
            out.append((x, z0, z1))
    return out


def _mesh_pos(length, ce, v):
    """Mesh bar positions as the engine sets them out: from the first bar's offset (not under the end cover plus
    half the bar) to the last, worked from the middle outward; by quantity they are spread evenly."""
    half = sp.dia(v) / 2.0
    lo, hi = max(ce + half, float(v.get("o1", 0))), length - max(ce + half, float(v.get("o2", 0)))
    if hi < lo:
        return []
    if v.get("mode") == u"Quantity":
        n = max(2, int(v.get("qty", 2)))
        return [lo + (hi - lo) * i / float(n - 1) for i in range(n)]
    return sp.centre_pos(lo, hi, float(v.get("sp", 200)))


def _wall_sections(st, vx, hy, rows, shape, hook_info):
    """The wall's two sections: in plan (a cut along a horizontal bar, across the thickness) and in elevation
    (a cut through a vertical bar, the thickness drawn wider than true). Both stack the layers from the centre
    outward and give the face cover that results."""
    g, v, h, xl, sb = st["Wall"]["geo"], st["Wall"]["vb"], st["Wall"]["hb"], st["Wall"]["xl"], st["Wall"]["sb"]
    lay = sp.wall_layers(st)
    T, L, H = float(g["Tw"]), float(g["Lw"]), float(g["Hw"])
    dv, dh = sp.dia(v), sp.dia(h)
    vy = lay["y_out"] if sp.WALL_OUTER == u"v" else lay["y_in"]            # centre line of each layer, from the middle
    hyy = lay["y_in"] if sp.WALL_OUTER == u"v" else lay["y_out"]
    sides = (1, -1) if lay["faces"] else (1,)
    bad = not lay["ok"]
    mark = u"#e74c3c" if bad else DIM
    out = []

    # ---- plan section: cut through a horizontal bar near the middle of the height ----
    zc = min(hy, key=lambda z: abs(z - H / 2.0)) if hy else H / 2.0
    pw, ph = 330.0, 56.0
    sx, sy = pw / L, ph / T
    x0, y0 = 40.0, 58.0
    X = lambda x: x0 + x * sx
    Yp = lambda y: y0 + ph / 2.0 - y * sy
    q = _Pic()
    hits = _row_hits(rows, zc, u"z")
    spans = _pspans(shape, zc, u"z", 0, L) if shape else [(0.0, L)]
    for a, b in _clip([(0.0, L)], spans, 0.0):
        for pa, pb in _cut_seg(a, b, hits):
            q.rect(X(pa), y0, (pb - pa) * sx, ph, LINE, FILL)
    for sd in sides:
        if h["on"]:
            for pa, pb in _clip(_cut_seg(g["ce"], L - g["ce"], hits), spans, g["ce"]):
                q.bl("wsh", X(pa), Yp(sd * hyy), X(pb), Yp(sd * hyy), h["col"], max(1.6, dh * sy))
        if v["on"]:
            for x in vx:
                if not any(a < x < b for a, b in hits) and any(a <= x <= b for a, b in spans):
                    q.pt("wsv", X(x), Yp(sd * vy), max(1.8, dv * sy / 2.0), v["col"])
    if xl["on"]:
        xs_ = [min(vx, key=lambda q_: abs(q_ - xx)) for xx in sp.pos(L, g["ce"], g["ce"], {"mode": u"Spacing", "sp": xl["sh"]})] if vx else []
        yo = max(vy, hyy) + max(dv, dh) / 2.0
        for xx in sorted(set(xs_)):
            if not any(a < xx < b for a, b in hits) and any(a <= xx <= b for a, b in spans):
                q.line(X(xx), Yp(-yo), X(xx), Yp(yo), u"#7F8C8D", 1.4)
    q.dim_v(x0 - 16, y0, y0 + ph, u"%d" % T)
    q.text(x0 + pw + 6, y0 + 10, u"cover %d mm" % round(lay["cover"]), u"start")
    q.text(x0 + pw + 6, y0 + 24, u"min %d mm" % round(lay["minimum"]), u"start")
    if bad:
        q.text(x0 + pw + 6, y0 + 38, u"does not fit", u"start")
    q.text(x0, y0 - 12, u"Plan section at z = %d (thickness drawn wider than true)" % round(zc), u"start")
    q.tag("wsv", x0 + pw * 0.5, y0 + ph + 30, _ml(u"V1", len(vx), v["type"], v["sp"] if v["mode"] == u"Spacing" else None))
    q.tag("wsh", x0 + pw * 0.2, y0 + ph + 46, _ml(u"H1", len(hy), h["type"], h["sp"] if h["mode"] == u"Spacing" else None))
    out.append((u"Plan section", 440, y0 + ph + 66, q.s))

    # ---- elevation section: cut through a vertical bar clear of openings ----
    free = [x for x in vx if not _row_hits(rows, x, u"x")] or vx or [L / 2.0]
    xc = min(free, key=lambda x: abs(x - L / 2.0))
    eh, ew = 230.0, 64.0
    ex_, ey_ = 60.0, 40.0
    sz = eh / H
    sw = ew / T
    Ye = lambda z: ey_ + eh - z * sz
    Xe = lambda y: ex_ + ew / 2.0 + y * sw
    e = _Pic()
    spz = _pspans(shape, xc, u"x", 0, H) if shape else [(0.0, H)]
    for a, b in spz:
        e.rect(ex_, Ye(b), ew, (b - a) * sz, LINE, FILL)
    hk = hook_info
    for sd in sides:
        if v["on"]:
            for a, b in _clip(_cut_seg(g["ce"], H - g["ce"], _row_hits(rows, xc, u"x")), spz, g["ce"]):
                e.bl("wev", Xe(sd * vy), Ye(a), Xe(sd * vy), Ye(b), v["col"], max(1.6, dv * sw))
                if hk[0] and b >= H - g["ce"] - 1:       # the hook turns inward round the horizontal bar
                    e.line(Xe(sd * vy), Ye(b), Xe(sd * hyy), Ye(b) + 5, v["col"], max(1.4, dv * sw * 0.8))
                    e.line(Xe(sd * hyy), Ye(b) + 5, Xe(sd * hyy), Ye(b) + 18, v["col"], max(1.4, dv * sw * 0.8))
        if h["on"]:
            for z in hy:
                if not any(a < z < b for a, b in spz) or any(r["x"] < xc < r["x"] + r["w"] and r["y"] < z < r["y"] + r["h"] for r in rows):
                    continue
                e.pt("weh", Xe(sd * hyy), Ye(z), max(1.8, dh * sw / 2.0), h["col"])
    if xl["on"]:
        zl = [min(hy, key=lambda q_: abs(q_ - zz)) for zz in sp.pos(H, g["ce"], g["ce"], {"mode": u"Spacing", "sp": xl["sv"]})] if hy else []
        for zz in sorted(set(zl)):
            if any(a <= zz <= b for a, b in spz) and not any(r["x"] < xc < r["x"] + r["w"] and r["y"] < zz < r["y"] + r["h"] for r in rows):
                e.line(Xe(-vy), Ye(zz), Xe(vy), Ye(zz), u"#7F8C8D", 1.4)
    if sb["on"]:
        e.bl("web", Xe(0), Ye(-min(float(sb["lap"]), H * 0.15)), Xe(0), Ye(min(700.0, H * 0.3)), sb["col"] if "col" in sb else u"#16A085", 2)
    e.dim_h(ex_, ex_ + ew, ey_ - 16, u"%d" % T)
    e.text(ex_ + ew + 8, ey_ + 12, u"cover %d mm" % round(lay["cover"]), u"start")
    e.text(ex_ + ew + 8, ey_ + 26, u"gap at centre %d" % round(lay["gap"]), u"start")
    if bad:
        e.text(ex_ + ew + 8, ey_ + 40, u"BELOW minimum %d" % round(lay["minimum"]), u"start")
    e.text(ex_ - 14, ey_ - 30, u"Elevation section at x = %d (thickness drawn wider than true)" % round(xc), u"start")
    e.tag("wev", ex_ + ew + 40, ey_ + eh * 0.5, _ml(u"V1", u"", v["type"]))
    e.tag("weh", ex_ + ew + 40, ey_ + eh * 0.7, _ml(u"H1", u"", h["type"]))
    out.append((u"Elevation section", 440, ey_ + eh + 30, e.s))
    return out


def _wall(st):
    g, rows, v, h, ob = st["Wall"]["geo"], st["Wall"]["op"]["rows"], st["Wall"]["vb"], st["Wall"]["hb"], st["Wall"]["ob"]
    s = _fit(g["Lw"], g["Hw"], 200, 140)
    W, Hh = g["Lw"] * s, g["Hw"] * s
    x0, y0 = 104, 84
    p = _Pic()
    shape = g.get("shape")
    X = lambda x: x0 + x * s
    Y = lambda y: y0 + Hh - y * s
    if shape:
        p.fpoly([(X(a), Y(b)) for a, b in shape], LINE, FILL_WALL)
    else:
        p.rect(x0, y0, W, Hh, LINE, FILL_WALL)
    cut = ob["on"] and ob["cut"]
    nv = nh = 0
    vx, hy, td, ld = [], [], [], []
    hook, hk_cos, hr_px, hk_sin, hk_r = _hook_geometry(st, s)
    if h["on"]:
        hy = _mesh_pos(g["Hw"], g["ce"], h)
    for y in hy:
        nh += 1
        hits = _row_hits(rows, y, u"z") if cut else []
        segs_ = _cut_seg(g["ce"], g["Lw"] - g["ce"], hits)
        if shape:
            segs_ = _clip(segs_, _pspans(shape, y, u"z", 0, g["Lw"]), g["ce"])
        for sg in segs_:
            p.bl("wh", X(sg[0]), Y(y), X(sg[1]), Y(y), h["col"], _w(h, 1.4))
    if v["on"]:
        vx = _mesh_pos(g["Lw"], g["ce"], v)
    for x in vx:
        nv += 1
        hits = _row_hits(rows, x, u"x") if cut else []
        segs_ = _cut_seg(g["ce"], g["Hw"] - g["ce"], hits)
        topz = g["Hw"] - g["ce"]
        if shape:
            sps_ = _pspans(shape, x, u"x", 0, g["Hw"])
            segs_ = _clip(segs_, sps_, g["ce"])
            topz = max([b for a, b in sps_] or [g["Hw"]]) - g["ce"]
        for sg in segs_:
            p.bl("wv", X(x), Y(sg[0]), X(x), Y(sg[1]), v["col"], _w(v, 2))
            if hook and sg[1] >= topz - 1:
                # the top hook, seen from the front: a half circle that narrows as it turns
                # a short slanted tick: the hook's leg, turned by the rotation (13 px long)
                p.poly([(X(x), Y(sg[1])), (X(x) - hk_sin * 13.2, Y(sg[1]) + hk_cos * 13.2)], v["col"], _w(v, 2))
    # --- extras: stiffeners, free-end U-bars, starter bars, cross links, fabric ---
    for key in ("ls", "rs", "is"):
        sv_ = st["Wall"][key]
        if sv_["on"]:
            xx = {"ls": g["ce"] + sv_["o1"], "rs": g["Lw"] - g["ce"] - sv_["o2"], "is": g["Lw"] / 2.0}[key]
            p.bl("ws", X(xx), Y(g["ce"] + sv_["o1"]), X(xx), Y(g["Hw"] - g["ce"] - sv_["o2"]), sv_["col"], _w(sv_, 3))
    dd_ = st["Wall"]["dd"]
    duct_list = _ducts(g, dd_, rows, shape)
    hd = sp.duct_outside(dd_) / 2.0
    for xx, za, zb in duct_list:
        for sx in (-1, 1):
            p.bl("wd", X(xx + sx * hd), Y(za), X(xx + sx * hd), Y(zb), dd_["col"], 1.2)
        p.bl("wd", X(xx - hd), Y(zb if za < 1 else za), X(xx + hd), Y(zb if za < 1 else za), dd_["col"], 1.2)
    we_, sb_, xl_, fa_ = st["Wall"]["we"], st["Wall"]["sb"], st["Wall"]["xl"], st["Wall"]["fa"]
    if we_["on"]:
        for xx in (g["ce"] + 15, g["Lw"] - g["ce"] - 15):
            p.bl("we", X(xx), Y(g["ce"]), X(xx), Y(g["Hw"] - g["ce"]), u"#8E44AD", _w(we_, 2.4))
    if sb_["on"]:
        for xx in sp.pos(g["Lw"], g["ce"], g["ce"], {"mode": u"Spacing", "sp": sb_["sp"]}):
            p.bl("wb", X(xx) + 2, Y(0), X(xx) + 2, Y(sb_["lap"]), u"#16A085", _w(sb_, 2))
    if xl_["on"]:
        zs_ = sp.pos(g["Hw"], g["ce"], g["ce"], {"mode": u"Spacing", "sp": xl_["sv"]})
        xs_ = sp.pos(g["Lw"], g["ce"], g["ce"], {"mode": u"Spacing", "sp": xl_["sh"]})
        if len(zs_) * len(xs_) <= 400:
            for zz in zs_:
                for xx in xs_:
                    p.pt("wx", X(xx), Y(zz), _r(xl_, 1.8), u"#7F8C8D")
    if fa_["on"]:
        for xx in sp.pos(g["Lw"], g["ce"], g["ce"], {"mode": u"Spacing", "sp": 200}):
            p.bl("wf", X(xx) - 1.5, Y(g["ce"]), X(xx) - 1.5, Y(g["Hw"] - g["ce"]), u"#B0A090", 0.8)
        for zz in sp.pos(g["Hw"], g["ce"], g["ce"], {"mode": u"Spacing", "sp": 200}):
            p.bl("wf", X(g["ce"]), Y(zz) - 1.5, X(g["Lw"] - g["ce"]), Y(zz) - 1.5, u"#B0A090", 0.8)
    for ri, r in enumerate(rows):
        if not _cut_shape(p, r, X, Y):
            p.rect(X(r["x"]), Y(r["y"] + r["h"]), r["w"] * s, r["h"] * s, u"#ddd", CUTFILL)
        if ob["on"]:
            # bars round the opening stay inside the panel: none below the base or past an edge, no sill or
            # lower diagonals when the opening runs down to the base (a door), none past a side edge
            e, col = ob["ex"], ob["col"]
            ce_, Lw_, Hw_ = g["ce"], float(g["Lw"]), float(g["Hw"])
            has_sill = r["y"] - 56.0 >= ce_ + 50.0
            xa_, xb_ = max(r["x"] - e, ce_), min(r["x"] + r["w"] + e, Lw_ - ce_)
            za_ = max(r["y"] - e, ce_) if has_sill else ce_
            zb_ = min(r["y"] + r["h"] + e, Hw_ - ce_)
            for i in range(ob["jq"]):
                d = 60 + i * 45
                for xj in (r["x"] - d, r["x"] + r["w"] + d):
                    if ce_ <= xj <= Lw_ - ce_:
                        p.bl("wo", X(xj), Y(za_), X(xj), Y(zb_), col, 2)
            for j in range(ob["hq"]):
                d2 = 60 + j * 45
                if r["y"] + r["h"] + d2 <= Hw_ - ce_:
                    p.bl("wo", X(xa_), Y(r["y"] + r["h"] + d2), X(xb_), Y(r["y"] + r["h"] + d2), col, 2)
                if has_sill and r["y"] - d2 >= ce_:
                    p.bl("wo", X(xa_), Y(r["y"] - d2), X(xb_), Y(r["y"] - d2), col, 2)
            corners = [(r["x"], r["y"] + r["h"], -1, 1), (r["x"] + r["w"], r["y"] + r["h"], 1, 1)]
            if has_sill:
                corners += [(r["x"], r["y"], -1, -1), (r["x"] + r["w"], r["y"], 1, -1)]
            for k in range(ob["dq"]):
                o = k * 60 + ob.get("do", 75) * 0.7071
                for cx_, cy_, sx_, sy_ in corners:
                    a_ = (cx_ + sx_ * o, cy_ + sy_ * (o + 300))
                    b_ = (cx_ + sx_ * (o + 300), cy_ + sy_ * o)
                    if all(ce_ <= q_[0] <= Lw_ - ce_ and ce_ <= q_[1] <= Hw_ - ce_ for q_ in (a_, b_)):
                        p.line(X(a_[0]), Y(a_[1]), X(b_[0]), Y(b_[1]), col, 2)
        if ri == 0 and not shape:
            td.append({"a": x0, "b": X(r["x"]), "t": r["x"], "v": r["x"]})
            td.append({"a": X(r["x"]), "b": X(r["x"] + r["w"]), "t": r["w"], "v": r["w"]})
            ld.append({"a": Y(r["y"]), "b": Y(0), "t": r["y"], "v": r["y"]})
            ld.append({"a": Y(r["y"] + r["h"]), "b": Y(r["y"]), "t": r["h"], "v": r["h"]})
    if len(vx) > 1 and not shape:
        td.append({"a": X(vx[0]), "b": X(vx[1]), "t": u"@%s" % (v["sp"] if v["mode"] == u"Spacing" else int(round(vx[1] - vx[0]))), "v": vx[1] - vx[0]})
    if len(hy) > 1 and not shape:
        ld.append({"a": Y(hy[0]), "b": Y(hy[1]), "t": u"@%s" % (h["sp"] if h["mode"] == u"Spacing" else int(round(hy[1] - hy[0]))), "v": hy[1] - hy[0]})
    td.append({"a": x0, "b": x0 + W, "t": g["Lw"], "v": g["Lw"]})
    ld.append({"a": y0, "b": y0 + Hh, "t": g["Hw"], "v": g["Hw"]})
    p.layout_dims("top", td, x0, y0)
    p.layout_dims("left", ld, x0, y0)
    if vx:
        p.tag("wv", x0 + W + 30, y0 + 10, _ml(u"V1", len(vx), v["type"], v["sp"] if v["mode"] == u"Spacing" else None))
    if hy:
        p.tag("wh", x0 + W + 30, y0 + Hh + 16, _ml(u"H1", len(hy), h["type"], h["sp"] if h["mode"] == u"Spacing" else None))
    if ob["on"] and rows:
        p.tag("wo", x0 + W + 30, y0 + Hh * 0.55, _ml(u"O1", u"", ob["type"]))
    if duct_list:
        p.tag("wd", x0 + W + 30, y0 + Hh * 0.8, u"DD  %dx %s @%s" % (len(duct_list), dd_["size"], dd_["sp"]))
    elev = (u"Elevation, %d vertical and %d horizontal bars, %d opening(s)" % (nv, nh, len(rows)), 440, Hh + y0 + 24, p.s)

    secs = _wall_sections(st, vx, hy, rows, shape, (hook, hk_cos, hr_px, hk_sin, hk_r))
    lay = sp.wall_layers(st)
    cov = _cover_view(g["Tw"], 600, {"t": g["ce"], "b": g["ce"], "l": int(round(lay["cover"])), "r": int(round(lay["cover"]))},
                      {"t": u"End", "b": u"End", "l": u"Face 1 (you get)", "r": u"Face 2 (you get)"})
    return [elev] + secs + [cov]


def _beam(st):
    g, tb, bb, sf, stt = st["Beam"]["geo"], st["Beam"]["tb"], st["Beam"]["bb"], st["Beam"]["sf"], st["Beam"]["st"]
    s = _fit(g["Ls"], g["Hb"], 300, 70)
    W, Hh = g["Ls"] * s, g["Hb"] * s
    x0, y0 = 64, 84
    p = _Pic()
    p.rect(x0, y0, W, Hh, LINE, FILL)
    yT = y0 + max(g["ct"] * s, 2) + 2
    yB = y0 + Hh - max(g["cb"] * s, 2) - 2
    p.bl("bt", x0 + 4, yT, x0 + W - 4, yT, tb["col"], _w(tb, 1))
    p.line(x0 + 4, yT, x0 + 4 + tb["ex"] * s, yT, tb["col"], _w(tb, 3))
    p.line(x0 + W - 4, yT, x0 + W - 4 - tb["ex"] * s, yT, tb["col"], _w(tb, 3))
    for l in range(bb["layers"]):
        p.bl("bb", x0 + 4, yB - l * 5, x0 + W - 4, yB - l * 5, bb["col"], _w(bb, 2.5))
    if tb["qs"] > tb["qm"]:
        for xa_, xb_ in ((x0 + 4, x0 + 4 + tb["ex"] * s), (x0 + W - 4 - tb["ex"] * s, x0 + W - 4)):
            p.bl("bt", xa_, yT + 4, xb_, yT + 4, tb["col"], _w(tb, 2.5))
    an_ = st["Beam"].get("an")
    if an_ and an_["how"] != u"Straight":
        hl_ = (an_["hl"] if an_["how"] == u"Hooked" else an_["len"]) * s
        hl_ = min(max(hl_, 4), Hh * 0.6)
        p.line(x0 + 4, yB, x0 + 4, yB - hl_, bb["col"], _w(bb, 2.5))
        p.line(x0 + W - 4, yB, x0 + W - 4, yB - hl_, bb["col"], _w(bb, 2.5))
    if (g["Hb"] >= 700) if sf["auto"] else sf["on"]:
        p.bl("bt", x0 + 4, (yT + yB) / 2.0, x0 + W - 4, (yT + yB) / 2.0, sf["col"], _w(sf, 1.4))
    xs, y = [], g["ce"]
    while y < g["Ls"] - g["ce"]:
        xs.append(y)
        p.bl("bs", x0 + y * s, yT, x0 + y * s, yB, stt["col"], _w(stt, 1))
        y += stt["s1"] if (y < stt["zl"] or y > g["Ls"] - stt["zl"]) else stt["s2"]
    td = [{"a": x0, "b": x0 + W, "t": u"Span %s" % g["Ls"], "v": g["Ls"]},
          {"a": x0, "b": x0 + stt["zl"] * s, "t": u"zone %s" % stt["zl"], "v": stt["zl"]}]
    if len(xs) > 2:
        td.append({"a": x0 + xs[0] * s, "b": x0 + xs[1] * s, "t": u"@%d" % round(xs[1] - xs[0]), "v": xs[1] - xs[0]})
        mi = len(xs) // 2
        td.append({"a": x0 + xs[mi] * s, "b": x0 + xs[mi + 1] * s, "t": u"@%d" % round(xs[mi + 1] - xs[mi]), "v": xs[mi + 1] - xs[mi]})
    p.layout_dims("top", td, x0, y0)
    p.layout_dims("left", [{"a": y0, "b": y0 + Hh, "t": g["Hb"], "v": g["Hb"]}], x0, y0)
    p.tag("bt", x0 + W + 30, yT - 10, _ml(u"T1", tb["qs"], tb["type"]))
    p.tag("bs", x0 + W + 30, y0 + Hh * 0.5, _ml(u"ST1", u"", stt["type"], u"%s/%s" % (stt["s1"], stt["s2"])))
    p.tag("bb", x0 + W + 30, yB + 12, _ml(u"B1", bb["layers"] * bb["qty"], bb["type"]))
    elev = (u"Elevation, %d stirrups, %s legs" % (len(xs), stt["legs"]), 540, Hh + y0 + 24, p.s)

    s2 = _fit(g["Wb"], g["Hb"], 70, 100)
    w2, h2 = g["Wb"] * s2, g["Hb"] * s2
    x2, y2 = 100, 48
    cs, ct, cbp = max(g["cs"] * s2, 3), max(g["ct"] * s2, 3), max(g["cb"] * s2, 3)
    ix, iw = x2 + cs + 4, w2 - 2 * cs - 8
    eff = (g["Hb"] >= 700) if sf["auto"] else sf["on"]
    q = _Pic()
    q.rect(x2, y2, w2, h2, LINE, FILL)
    q.rect(x2 + cs, y2 + ct, w2 - 2 * cs, h2 - ct - cbp, stt["col"], None)
    for i in range(tb["qs"]):
        q.pt("bst", ix + iw * (0.5 if tb["qs"] == 1 else i / float(tb["qs"] - 1)), y2 + ct + 4, _r(tb, 3.5), tb["col"])
    for k in range(bb["layers"]):
        for j in range(bb["qty"]):
            q.pt("bsb", ix + iw * (0.5 if bb["qty"] == 1 else j / float(bb["qty"] - 1)),
                 y2 + h2 - cbp - 4 - k * max(7, (sp.dia(bb) + bb["gap"]) * s2), _r(bb, 3.5), bb["col"])
    if eff:
        for a in range(sf["q"]):
            yy = y2 + h2 * (0.3 + 0.4 * (0.5 if sf["q"] == 1 else a / float(sf["q"] - 1)))
            q.pt("bss", x2 + cs + 3, yy, _r(sf, 3), sf["col"])
            q.pt("bss", x2 + w2 - cs - 3, yy, _r(sf, 3), sf["col"])
    q.sg["bsr"] = [(x2 + cs, y2 + ct, x2 + w2 - cs, y2 + ct), (x2 + cs, y2 + h2 - cbp, x2 + w2 - cs, y2 + h2 - cbp),
                   (x2 + cs, y2 + ct, x2 + cs, y2 + h2 - cbp), (x2 + w2 - cs, y2 + ct, x2 + w2 - cs, y2 + h2 - cbp)]
    q.dim_h(x2, x2 + w2, y2 - 16, g["Wb"])
    q.dim_v(x2 - 14, y2, y2 + h2, g["Hb"])
    q.tag("bst", x2 + w2 + 34, y2 + 4, _ml(u"T1", tb["qs"], tb["type"]))
    if eff:
        q.tag("bss", x2 + w2 + 34, y2 + h2 * 0.5 + 4, _ml(u"SB1", sf["q"] * 2, sf["type"]))
    else:
        q.tag("bsr", x2 + w2 + 34, y2 + h2 * 0.5 + 4, u"ST1  %s %s legs" % (stt["type"], stt["legs"]))
    q.tag("bsb", x2 + w2 + 34, y2 + h2 - 6, _ml(u"B1", bb["layers"] * bb["qty"], bb["type"]))
    sect = (u"Section at cursor" + (u" (with side bars)" if eff else u""), 420, h2 + y2 + 24, q.s)
    cov = _cover_view(g["Wb"], g["Hb"], {"t": g["ct"], "b": g["cb"], "l": g["cs"], "r": g["cs"]},
                      {"t": u"Top", "b": u"Bottom", "l": u"Side", "r": u"Side"})
    return [elev, sect, cov]


def _slab(st):
    g, rows, bm, tm, eb, ob = st["Slab"]["geo"], st["Slab"]["op"]["rows"], st["Slab"]["bm"], st["Slab"]["tm"], st["Slab"]["eb"], st["Slab"]["ob"]
    s = _fit(g["A"], g["Bs"], 200, 130)
    W, Hh = g["A"] * s, g["Bs"] * s
    x0, y0 = 104, 84
    p = _Pic()
    shape = g.get("shape")
    X = lambda x: x0 + x * s
    Y = lambda y: y0 + y * s
    if shape:
        p.fpoly([(X(a), Y(b)) for a, b in shape], LINE, FILL)
    else:
        p.rect(x0, y0, W, Hh, LINE, FILL)
    cut = ob["on"] and ob["cut"]
    td, ld = [], []
    ys = sp.pos(g["Bs"], g["ce"], g["ce"], {"mode": u"Spacing", "sp": bm["sy"]})
    xs = sp.pos(g["A"], g["ce"], g["ce"], {"mode": u"Spacing", "sp": bm["sx"]})
    for y in ys:
        hits = _row_hits(rows, y, u"z") if cut else []
        segs_ = _cut_seg(g["ce"], g["A"] - g["ce"], hits)
        if shape:
            segs_ = _clip(segs_, _pspans(shape, y, u"z", 0, g["A"]), g["ce"])
        for sg in segs_:
            p.bl("sh", X(sg[0]), Y(y), X(sg[1]), Y(y), bm["col"], _w(bm, 1.6))
    for x in xs:
        hits = _row_hits(rows, x, u"x") if cut else []
        segs_ = _cut_seg(g["ce"], g["Bs"] - g["ce"], hits)
        if shape:
            segs_ = _clip(segs_, _pspans(shape, x, u"x", 0, g["Bs"]), g["ce"])
        for sg in segs_:
            p.bl("sv", X(x), Y(sg[0]), X(x), Y(sg[1]), bm["col"], _w(bm, 1.6))
    if eb["on"]:
        for x in sp.pos(g["A"], g["ce"], g["ce"], {"mode": u"Spacing", "sp": eb["sp"] * 3}):
            p.line(X(x), Y(0), X(x), Y(min(eb["len"], g["Bs"])), eb["col"], _w(eb, 1.4))
            p.line(X(x), Y(g["Bs"]), X(x), Y(max(g["Bs"] - eb["len"], 0)), eb["col"], _w(eb, 1.4))
    for ri, r in enumerate(rows):
        if not _cut_shape(p, r, X, Y):
            p.rect(X(r["x"]), Y(r["y"]), r["w"] * s, r["h"] * s, u"#ddd", CUTFILL)
        if ob["on"]:
            e, col = ob["ex"], ob["col"]
            X0, X1, Y0, Y1 = r["x"], r["x"] + r["w"], r["y"], r["y"] + r["h"]
            for i in range(ob["tq"]):
                d = 60 + i * 45
                p.bl("so", X(X0 - e), Y(Y0 - d), X(X1 + e), Y(Y0 - d), col, 2)
                p.bl("so", X(X0 - e), Y(Y1 + d), X(X1 + e), Y(Y1 + d), col, 2)
                p.bl("so", X(X0 - d), Y(Y0 - e), X(X0 - d), Y(Y1 + e), col, 1.4)
                p.bl("so", X(X1 + d), Y(Y0 - e), X(X1 + d), Y(Y1 + e), col, 1.4)
            for k in range(ob["cq"]):
                o = k * 60
                for cx_, cy_, sx_, sy_ in ((X0, Y0, -1, -1), (X1, Y0, 1, -1), (X0, Y1, -1, 1), (X1, Y1, 1, 1)):
                    p.line(X(cx_ + sx_ * o), Y(cy_ + sy_ * (o + 300)), X(cx_ + sx_ * (o + 300)), Y(cy_ + sy_ * o), col, 2)
        if ri == 0 and not shape:
            td.append({"a": x0, "b": X(r["x"]), "t": r["x"], "v": r["x"]})
            td.append({"a": X(r["x"]), "b": X(r["x"] + r["w"]), "t": r["w"], "v": r["w"]})
            ld.append({"a": Y(0), "b": Y(r["y"]), "t": r["y"], "v": r["y"]})
            ld.append({"a": Y(r["y"]), "b": Y(r["y"] + r["h"]), "t": r["h"], "v": r["h"]})
    if len(xs) > 1 and not shape:
        td.append({"a": X(xs[0]), "b": X(xs[1]), "t": u"@%s" % bm["sx"], "v": bm["sx"]})
    if len(ys) > 1 and not shape:
        ld.append({"a": Y(ys[0]), "b": Y(ys[1]), "t": u"@%s" % bm["sy"], "v": bm["sy"]})
    td.append({"a": x0, "b": x0 + W, "t": g["A"], "v": g["A"]})
    ld.append({"a": y0, "b": y0 + Hh, "t": g["Bs"], "v": g["Bs"]})
    p.layout_dims("top", td, x0, y0)
    p.layout_dims("left", ld, x0, y0)
    p.tag("sv", x0 + W + 40, y0 + Hh - 10, _ml(u"BX", u"", bm["type"], bm["sx"]))
    p.tag("sh", x0 + W - 90, y0 + Hh + 18, _ml(u"BY", u"", bm["type"], bm["sy"]))
    if ob["on"] and rows:
        p.tag("so", x0 + W + 40, y0 + Hh * 0.6, _ml(u"O1", u"", ob["type"]))
    plan = (u"Plan, bottom mesh, %d opening(s)" % len(rows), 470, Hh + y0 + 30, p.s)

    s2 = _fit(600, g["t"], 200, 40)
    sw, sh = 600 * s2, g["t"] * s2
    x2, y2 = 104, 44
    ctp, cbp = max(g["ct"] * s2, 3), max(g["cb"] * s2, 3)
    q = _Pic()
    q.rect(x2, y2, sw, sh, LINE, FILL)
    q.bl("sst", x2 + 8, y2 + ctp, x2 + sw - 8, y2 + ctp, tm["col"] if tm["on"] else u"#444", 3)
    q.bl("ssb", x2 + 8, y2 + sh - cbp, x2 + sw - 8, y2 + sh - cbp, bm["col"], _w(bm, 3))
    if st["Slab"]["su"]["on"]:
        q.line(x2 + 8, y2 + ctp, x2 + 8 + min(st["Slab"]["su"]["ex"] * s2, sw / 3.0), y2 + ctp, u"#E0A030", 5)
    q.dim_v(x2 - 62, y2, y2 + sh, u"t %s" % g["t"])
    q.dim_v(x2 - 14, y2, y2 + ctp, u"ct %s" % g["ct"])
    q.dim_v(x2 - 14, y2 + sh - cbp, y2 + sh, u"cb %s" % g["cb"])
    q.tag("ssb", x2 + sw + 30, y2 + sh + 14, _ml(u"BX", u"", bm["type"], bm["sx"]))
    if tm["on"]:
        q.tag("sst", x2 + sw + 30, y2 - 6, _ml(u"TX", u"", tm["type"], tm["sx"]))
    sect = (u"Section", 470, sh + y2 + 44, q.s)
    cov = _cover_view(600, g["t"], {"t": g["ct"], "b": g["cb"], "l": g["ce"], "r": g["ce"]},
                      {"t": u"Top", "b": u"Bottom", "l": u"Edge", "r": u"Edge"})
    return [plan, sect, cov]


def _stair(st):
    sg = st["Stair"]
    g, ft, mb, ac, ms, cv = sg["geo"], sg["ft"], sg["mb"], sg["ac"], sg["ms"], sg["cv"]
    try:
        sz, eff, _entered = sp.stair_values(st)
        plan = sc.layout(sz, sc.bar_numbers(sg))
    except ValueError:
        return [(u"Section", 470, 120, [("text", 235, 60, u"The stair sizes do not work yet", u"middle", False)])]
    prof = sc.profile(sz)
    foot = plan["footing"]
    x_end = sz["run_length"] + sz["xyz"]
    zlo = foot[2] if foot else 0.0
    s1 = _fit(max(x_end, foot[1] if foot else 1), sz["rise"] - zlo, 290, 170)
    x0, yb = 74, 24 + sz["rise"] * s1
    fx = lambda x: x0 + x * s1
    fz = lambda z: yb - z * s1
    p = _Pic()
    p.poly([(fx(a), fz(b)) for a, b in prof] + [(fx(prof[0][0]), fz(prof[0][1]))], LINE, 1.6)
    if foot:
        p.rect(fx(foot[0]), fz(foot[3]), (foot[1] - foot[0]) * s1, (foot[3] - foot[2]) * s1, LINE, FILL)
    main = plan["main"]
    for i in range(len(main) - 1 if mb["on"] else 0):
        p.bl("sm", fx(main[i][0]), fz(main[i][1]), fx(main[i + 1][0]), fz(main[i + 1][1]), mb["col"], _w(mb, 2.6))
    if mb["on"] and plan["hook"]:
        cx, cz = plan["hook_centre"]
        r = plan["hook_radius"]
        arc = [(fx(cx + r * math.cos(math.radians(180 + a))), fz(cz + r * math.sin(math.radians(180 + a))))
               for a in range(0, 181, 15)]
        p.poly(arc, mb["col"], _w(mb, 2.6))
        ux = cx + r
        p.bl("sm", fx(ux), fz(cz), fx(ux), fz(cz + plan["hook_length"]), mb["col"], _w(mb, 2.6))
    for bx_, bz_ in plan["bends"] + plan["across"]:
        p.pt("sa", fx(bx_), fz(bz_), _r(ac, 2.6), ac["col"])
    if plan["mesh"]:
        xa, xb, zm = plan["mesh"]
        p.bl("ss", fx(xa), fz(zm), fx(xb), fz(zm), ms["col"], _w(ms, 2.4))
    top = [{"a": fx(0), "b": fx(x_end), "t": u"%g" % round(x_end), "v": x_end}]
    if sz["xyz"] > 1:
        top.append({"a": fx(sz["run_length"]), "b": fx(x_end), "t": u"TL %g" % sz["xyz"], "v": sz["xyz"]})
    p.layout_dims("top", top, x0, fz(sz["rise"]))
    p.layout_dims("left", [{"a": fz(sz["rise"]), "b": fz(0), "t": u"%g" % round(sz["rise"]), "v": sz["rise"]}],
                  fx(0) - 6 - (fx(0) - x0), fz(sz["rise"]))
    p.text(fx(x_end / 2.0), yb + (foot and -foot[2] * s1 or 0) + 20,
           u"%d steps  %g x %g   SD %g" % (sz["risers"], round(sz["riser"], 1), sz["going"], eff))
    if mb["type"] and mb["on"]:
        n_main = dict((a, b) for a, b, _c in sp.stair_info(st))[u"Main bars"]
        p.tag("sm", fx(x_end) + 24, fz(sz["rise"]) + 30, _ml(u"M1", n_main, mb["type"], mb["sp"]))
    if plan["across"] or plan["bends"]:
        p.tag("sa", fx(x_end) + 24, fz(sz["rise"] * 0.45), _ml(u"A1", len(plan["across"]) + len(plan["bends"]), ac["type"], ac["sp"]))
    if plan["mesh"]:
        p.tag("ss", fx(x_end) + 24, fz(sz["rise"]) - 8, _ml(u"L1", u"", ms["type"], ms["sp"]))
    h1 = yb + (-foot[2] * s1 if foot else 0) + 36
    sect = (u"Section along the stair", 470, h1, p.s)

    # plan: the main bars across the width, up the stair
    run = x_end
    s2 = _fit(run, g["width"], 280, 120)
    q = _Pic()
    px0, py0 = 74, 40
    W2, H2 = run * s2, g["width"] * s2
    q.rect(px0, py0, W2, H2, LINE, FILL)
    for k in range(1, sz["risers"]):
        xr = px0 + (k - 1) * sz["going"] * s2 + sz["going"] * s2
        q.line(xr, py0, xr, py0 + H2, DIM, 0.6)
    cs_ = max(cv["cside"] * s2, 2)
    yy = sp.pos(g["width"], cv["cside"] + sp.dia(mb) / 2.0, cv["cside"] + sp.dia(mb) / 2.0, {"mode": u"Spacing", "sp": mb["sp"]})
    for y in (yy if mb["on"] else []):
        q.bl("sm", px0 + 3, py0 + y * s2, px0 + W2 - 3, py0 + y * s2, mb["col"], _w(mb, 2.2))
    if ac["on"]:
        for bx_, _bz in plan["across"]:
            xx = px0 + bx_ * s2
            q.bl("sa", xx, py0 + cs_, xx, py0 + H2 - cs_, ac["col"], _w(ac, 1.2))
    if plan["mesh"]:
        xa, xb, _zm = plan["mesh"]
        for y in sp.pos(g["width"], cv["cside"], cv["cside"], {"mode": u"Spacing", "sp": ms["sp"]}):
            q.bl("ss", px0 + xa * s2, py0 + y * s2, px0 + xb * s2, py0 + y * s2, ms["col"], _w(ms, 0.9))
        for x in sp.pos(xb - xa, 0, 0, {"mode": u"Spacing", "sp": ms["sp"]}):
            q.line(px0 + (xa + x) * s2, py0 + cs_, px0 + (xa + x) * s2, py0 + H2 - cs_, ms["col"], _w(ms, 0.9))
    q.layout_dims("top", [{"a": px0, "b": px0 + W2, "t": u"%g" % round(run), "v": run}], px0, py0)
    dl = [{"a": py0, "b": py0 + H2, "t": g["width"], "v": g["width"]}]
    if mb["on"] and len(yy) > 1:
        dl.append({"a": py0 + yy[0] * s2, "b": py0 + yy[1] * s2, "t": u"@%d" % round(yy[1] - yy[0]), "v": yy[1] - yy[0]})
    q.layout_dims("left", dl, px0, py0)
    if mb["on"]:
        q.tag("sm", px0 + W2 + 24, py0 + H2 * 0.5, _ml(u"M1", len(yy), mb["type"], _spacing(yy)))
    pln = (u"Plan of the stair", 470, py0 + H2 + 24, q.s)
    cov = _cover_view(g["width"], max(eff, 60), {"t": cv["ct"], "b": cv["cs"], "l": cv["cside"], "r": cv["cside"]},
                      {"t": u"Top", "b": u"Soffit", "l": u"Side", "r": u"Side"})
    return [sect, pln, cov]


def _block_engine():
    """The Block Wall engine's layout (its arithmetic needs no model; the module
    only needs Revit to import), or None outside Revit."""
    folder = op.join(op.dirname(op.abspath(__file__)), "..", "..", "Seed43.tab", "3D Tools.panel",
                     "Rebar.pushbutton", "tools", "Block Wall Rebar")
    folder = op.normpath(folder)
    if folder not in sys.path:
        sys.path.insert(0, folder)
    try:
        import block_engine
        return block_engine
    except Exception:
        return None


def _block(st):
    sg = st["Block"]
    g, vb, hb, lt, el, cn = sg["geo"], sg["vb"], sg["hb"], sg["lt"], sg["el"], sg["cn"]
    rows = sg["op"]["rows"]
    eng = _block_engine()
    if eng is None:
        return [(u"Elevation", 470, 100, [("text", 235, 50, u"The block drawing needs Revit", u"middle", False)])]
    L, H, T = float(g["Lw"]), float(g["Hw"]), float(g["Tw"])
    dia = lambda v: float(v["type"][1:]) if v.get("on") else 0.0
    o = {"L": L, "H": H, "T": T, "joins": {}, "openings": [(r["x"] - L / 2.0, r["x"] + r["w"] - L / 2.0, r["y"], r["y"] + r["h"]) for r in rows],
         "v_on": vb["on"], "v_dm": dia(vb), "v_sp": vb["sp"], "v_end": vb["end"], "v_below": vb["below"], "v_top": vb["top"],
         "jamb_off": vb["jamb"], "v_head": vb["head"],
         "e_on": el["on"], "e_gap": el["gap"], "e_dm": dia(el), "e_sp": el["sp"],
         "h_on": hb["on"], "h_dm": dia(hb), "h_count": hb["count"], "h_every": hb["every"], "h_top": hb["top"], "h_end": hb["end"],
         "l_on": lt["on"], "l_dm": dia(lt), "l_count": lt["count"], "l_bearing": lt["bearing"], "l_sill": lt["sill"],
         "l_gap": lt["gap"], "l_head": lt["head"], "l_link": lt["link"], "lk_dm": float(lt["ltype"][1:]) if lt["link"] else 0.0,
         "lk_sp": lt["lsp"], "c_on": cn["on"], "c_leg": cn["leg"]}
    plan = eng.layout(o)
    s1 = _fit(L, H + 120, 330, 140)
    x0, y0 = 64, 70
    W, Hh = L * s1, H * s1
    fx = lambda x: x0 + (x + L / 2.0) * s1
    fz = lambda z: y0 + Hh - z * s1
    p = _Pic()
    p.rect(x0, y0, W, Hh, LINE, FILL_WALL)
    for r in rows:
        p.rect(x0 + r["x"] * s1, fz(r["y"] + r["h"]), r["w"] * s1, r["h"] * s1, DIM, CUTFILL, True)
    for b in plan["vert"]:
        n = max(int(b["n"]), 1)
        for i in range(n):
            x = b["x0"] + (b["x1"] - b["x0"]) * (0.5 if n == 1 else i / float(n - 1))
            p.bl("bv", fx(x), fz(b["z0"]), fx(x), fz(b["z1"]), vb["col"], _w(vb, 1.6))
    for b in plan["horiz"]:
        p.bl("bh", fx(b["xa"]), fz(b["z"]), fx(b["xb"]), fz(b["z"]), hb["col"], _w(hb, 1.8))
    for b in plan["lintel"]:
        p.bl("bl", fx(b["xa"]), fz(b["z"]), fx(b["xb"]), fz(b["z"]), lt["col"], _w(lt, 2.2))
    for b in plan["link"]:
        for i in range(int(b["n"])):
            xx = b["xa"] + (b["xb"] - b["xa"]) * (0.5 if b["n"] == 1 else i / float(b["n"] - 1))
            p.bl("bk", fx(xx), fz(b["z0"]), fx(xx), fz(b["z1"]), u"#C0392B", _w({"type": lt["ltype"]}, 1.4))
    for b in plan["endlink"]:
        for i in range(int(b["n"])):
            zz = b["z0"] + (b["z1"] - b["z0"]) * (0.0 if b["n"] == 1 else i / float(b["n"] - 1))
            p.bl("be", fx(b["xo"]), fz(zz), fx(b["xi"]), fz(zz), u"#C0392B", _w(el, 1.4))
    for b in plan["corner"]:
        xs_ = [q_[0] for q_ in b["pts"]]
        p.bl("bc", fx(min(xs_)), fz(b["z"]), fx(max(xs_)), fz(b["z"]), u"#8E44AD", 2.2)
    p.layout_dims("top", [{"a": x0, "b": x0 + W, "t": u"%g" % L, "v": L}], x0, y0)
    p.layout_dims("left", [{"a": y0, "b": y0 + Hh, "t": u"%g" % H, "v": H}], x0, y0)
    if plan["vert"]:
        p.tag("bv", x0 + W + 28, y0 + 14, _ml(u"V1", sum(int(b["n"]) for b in plan["vert"]), vb["type"], vb["sp"]))
    if plan["horiz"]:
        p.tag("bh", x0 + W + 28, y0 + Hh * 0.45, _ml(u"H1", len(plan["horiz"]), hb["type"], hb["every"]))
    if plan["lintel"]:
        p.tag("bl", x0 + W + 28, y0 + Hh * 0.75, _ml(u"L1", len(plan["lintel"]), lt["type"]))
    elev = (u"Elevation, %d core bars, %d bond bars, %d lintel bars" % (
        sum(int(b["n"]) for b in plan["vert"]), len(plan["horiz"]), len(plan["lintel"])), 470, Hh + y0 + 24, p.s)

    s2 = _fit(T, 400, 90, 120)
    q = _Pic()
    qx, qy = 120, 40
    w2, h2 = T * s2, 400 * s2
    q.rect(qx, qy, w2, h2, LINE, FILL)
    face = 32.0 * s2
    q.rect(qx + face, qy + 20 * s2, w2 - 2 * face, h2 - 40 * s2, DIM, CUTFILL, True)
    q.pt("bs", qx + w2 / 2.0, qy + h2 / 2.0, max(sp.dia({"type": vb["type"]}) * s2 / 2.0, 3), vb["col"])
    q.dim_h(qx, qx + w2, qy - 12, T)
    q.tag("bs", qx + w2 + 30, qy + h2 / 2.0, _ml(u"V1", u"", vb["type"]))
    sect = (u"Plan through a core", 470, h2 + qy + 24, q.s)
    return [elev, sect]


def _nib_zs(hb, H, ce):
    if hb["rows"] > 0:
        return [H * (i + 0.5) / hb["rows"] for i in range(int(hb["rows"]))]
    return sp.pos(H, ce, ce, {"mode": u"Spacing", "sp": hb["sp"]})


def _nib(st):
    st = sp.nib_effective(st)
    sg = st["Nib"]
    g, vb, hb, tp, fe = sg["geo"], sg["vb"], sg["hb"], sg["tp"], sg["fe"]
    L, H, T = float(g["Lw"]), float(g["Hw"]), float(g["Tw"])
    emb = vb["embed"]
    s1 = _fit(L, H + emb, 320, 140)
    x0, y0 = 64, 70
    W, Hh = L * s1, H * s1
    fz = lambda z: y0 + Hh - z * s1
    p = _Pic()
    p.rect(x0, y0, W, Hh, LINE, FILL_WALL)
    p.rect(x0, y0 + Hh, W, emb * s1, LINE, FILL)
    xs = sp.pos(L, g["ce"], g["ce"], {"mode": u"Spacing", "sp": vb["sp"]})
    for x in xs:
        p.bl("nv", x0 + x * s1, fz(H - g["ce"]), x0 + x * s1, fz(-emb), vb["col"], _w(vb, 1.6))
    zs = _nib_zs(hb, H, g["ce"])
    for z in zs:
        p.bl("nh", x0 + g["ce"] * s1, fz(z), x0 + W - g["ce"] * s1, fz(z), hb["col"], _w(hb, 1.4))
    p.layout_dims("top", [{"a": x0, "b": x0 + W, "t": u"%g" % L, "v": L}], x0, y0)
    p.layout_dims("left", [{"a": y0, "b": y0 + Hh, "t": u"%g" % H, "v": H}], x0, y0)
    nf = 2 if vb["face"] == u"Both faces" else 1
    p.tag("nv", x0 + W + 28, y0 + 16, _ml(u"V1", len(xs) * nf, vb["type"], vb["sp"]))
    p.tag("nh", x0 + W + 28, y0 + Hh * 0.5, _ml(u"H1", len(zs) * (2 if hb["face"] == u"Both faces" else 1), hb["type"], hb["sp"] if hb["rows"] == 0 else None))
    elev = (u"Elevation, %d vertical and %d horizontal bars per face" % (len(xs), len(zs)), 470, Hh + emb * s1 + y0 + 24, p.s)

    s2 = _fit(T, H + emb, 90, 150)
    q = _Pic()
    qx, qy = 130, 40
    w2, h2 = T * s2, H * s2
    q.rect(qx, qy, w2, h2, LINE, FILL_WALL)
    q.rect(qx - 30, qy + h2, w2 + 60, emb * s2, LINE, FILL)
    if vb["shape"] == u"Link":
        q.rect(qx + g["cf1"] * s2, qy + g["ce"] * s2, w2 - (g["cf1"] + g["cf2"]) * s2, h2 - 2 * g["ce"] * s2, vb["col"], None)
        q.sg["nvs"] = [(qx + g["cf1"] * s2, qy + g["ce"] * s2, qx + g["cf1"] * s2, qy + h2 - g["ce"] * s2)]
    for i, c in enumerate([] if vb["shape"] == u"Link" else ([g["cf1"], g["cf2"]][:nf] if vb["face"] != u"Centre" else [T / 2.0])):
        x = qx + (c * s2 if (vb["face"] == u"Centre" or i == 0) else w2 - c * s2)
        yb = qy + h2 + emb * s2 * 0.7
        q.bl("nvs", x, qy + 4, x, yb, vb["col"], _w(vb, 2.4))
        if vb["foot"] == u"90° bend":
            dx = -vb["fl"] * s2 if x > qx + w2 / 2 else vb["fl"] * s2
            q.line(x, yb, x + dx, yb, vb["col"], _w(vb, 2.4))
    hxs = ([qx + w2 / 2.0] if hb["face"] == u"Centre" else
           ([qx + g["cf1"] * s2 + 4, qx + w2 - g["cf2"] * s2 - 4] if hb["face"] == u"Both faces" else [qx + g["cf1"] * s2 + 4]))
    for xh in hxs:
        for z in _nib_zs(hb, H, g["ce"])[:6]:
            q.pt("nhs", xh, qy + h2 - z * s2, _r(hb, 3), hb["col"])
    if tp["on"]:
        for k in range(int(tp["qty"])):
            q.pt("nts", qx + w2 * (0.5 if tp["qty"] == 1 else 0.15 + 0.7 * k / float(tp["qty"] - 1)), qy + g["ce"] * s2 + 4, _r(tp, 3), tp["col"])
    q.dim_h(qx, qx + w2, qy - 12, T)
    q.dim_v(qx - 10, qy, qy + h2, H)
    q.tag("nvs", qx + w2 + 34, qy + h2 * 0.4, _ml(u"V1", u"", vb["type"], vb["sp"]))
    q.tag("nhs", qx + w2 + 34, qy + h2 * 0.8, _ml(u"H1", u"", hb["type"], hb["sp"] if hb["rows"] == 0 else None))
    if tp["on"]:
        q.tag("nts", qx + w2 + 34, qy + 10, _ml(u"T1", tp["qty"], tp["type"]))
    cov = _cover_view(T, H if H < 4 * T else 4 * T, {"t": g["ce"], "b": g["ce"], "l": g["cf1"], "r": g["cf2"]},
                      {"t": u"Top", "b": u"Base", "l": u"Face 1", "r": u"Face 2"})
    return [elev, (u"Section", 470, h2 + emb * s2 + qy + 24, q.s), cov]


# ── PUBLIC ──────────────────────────────────────────────────────────────────

def draw_host(host, st):
    """The views of one host as [(title, width, height, shapes)]. "All"
    has no drawing (the window shows a summary instead)."""
    fn = {"Pad": _pad, "Column": _column, "Wall": _wall, "Beam": _beam, "Slab": _slab, "Stair": _stair, "Block": _block, "Nib": _nib}.get(host)
    return fn(st) if fn else []


def draw_all(st):
    """Every host's views, for the self test."""
    return dict((h, draw_host(h, st)) for h in ("Pad", "Column", "Wall", "Beam", "Slab", "Stair", "Block", "Nib"))
