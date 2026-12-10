# -*- coding: utf-8 -*-
"""Shared parts of the wall reinforcing tools (Block Wall Rebar and Precast
Wall Rebar): reading a straight wall into a frame, finding its openings and
joined walls, making and laying out native Revit rebar, and the tag that
lets a tool replace only its own bars.

A wall is set out in its own frame, in mm:

    x  along the wall, from its centre
    y  across the wall, from its centre, positive to the left
    z  up, from the wall's base

All the arithmetic that decides where bars go lives in each tool's engine
and uses only numbers; this module is the part that talks to Revit.
"""
import math

from System.Collections.Generic import List
from Autodesk.Revit import DB
from Autodesk.Revit.DB.Structure import (Rebar, RebarStyle, RebarHookOrientation,
                                         RebarHostData, RebarCoverType)

__all__ = ["MM", "eid", "WallFrame", "read_wall", "openings", "joins", "bar",
           "layout_set", "tag_bar", "tagged_bars", "remove_bars", "set_covers",
           "runs"]

# ── CONSTANTS ───────────────────────────────────────────────────────────────

MM = 304.8
MIN_PIECE = 100.0           # mm: a bar shorter than this is not made


# ── HELPERS (private to this file) ──────────────────────────────────────────

def _ft(mm):
    return mm / MM


def _curves(curves):
    out = List[DB.Curve]()
    for c in curves:
        out.Add(c)
    return out


def _solids(element):
    opts = DB.Options()
    opts.ComputeReferences = False
    opts.DetailLevel = DB.ViewDetailLevel.Fine
    out = []

    def walk(geo):
        for g in geo:
            if isinstance(g, DB.Solid) and g.Volume > 1e-9:
                out.append(g)
            elif isinstance(g, DB.GeometryInstance):
                walk(g.GetInstanceGeometry())
    walk(element.get_Geometry(opts))
    return out


def eid(element_id):
    """Integer value of an ElementId on any Revit (Value from 2024)."""
    try:
        return element_id.Value
    except AttributeError:
        return element_id.IntegerValue


# ── REVIT: reading the wall ─────────────────────────────────────────────────

class WallFrame(object):
    """The wall's frame: turns (x, y, z) in mm into model points."""

    # --- construction ---
    def __init__(self, centre, ux, length, thickness, height):
        self.centre = centre                    # XYZ: plan centre, at the base
        self.ux = DB.XYZ(ux.X, ux.Y, 0).Normalize()
        self.uy = DB.XYZ.BasisZ.CrossProduct(self.ux)     # to the left
        self.length = length                    # mm
        self.thickness = thickness              # mm
        self.height = height                    # mm

    # --- public methods ---
    def p(self, x, y, z):
        return self.centre + self.ux * _ft(x) + self.uy * _ft(y) + DB.XYZ.BasisZ * _ft(z)

    def to_frame(self, point):
        """A model point as (x, y, z) in mm."""
        d = point - self.centre
        return d.DotProduct(self.ux) * MM, d.DotProduct(self.uy) * MM, d.Z * MM


def read_wall(doc, wall):
    """The frame of a straight concrete or masonry wall, from its solid as
    cut. Raises ValueError for anything else."""
    if not isinstance(wall, DB.Wall):
        raise ValueError(u"Pick a wall.")
    curve = getattr(wall.Location, "Curve", None)
    if not isinstance(curve, DB.Line):
        raise ValueError(u"Only straight walls are supported.")
    data = RebarHostData.GetRebarHostData(wall)
    if data is None or not data.IsValidHost():
        raise ValueError(u"That wall cannot host rebar (is its structural material concrete or masonry?).")
    d = curve.GetEndPoint(1) - curve.GetEndPoint(0)
    ux = DB.XYZ(d.X, d.Y, 0).Normalize()
    uy = DB.XYZ.BasisZ.CrossProduct(ux)
    pts = []
    for s in _solids(wall):
        for e in s.Edges:
            for p in e.Tessellate():
                pts.append(p)
    if not pts:
        raise ValueError(u"That wall has no solid geometry to read its size from.")
    o = pts[0]
    xs = [(p - o).DotProduct(ux) for p in pts]
    ys = [(p - o).DotProduct(uy) for p in pts]
    zs = [p.Z for p in pts]
    cx = (max(xs) + min(xs)) / 2.0
    cy = (max(ys) + min(ys)) / 2.0
    centre = DB.XYZ(o.X, o.Y, min(zs)) + ux * cx + uy * cy
    return WallFrame(centre, ux, (max(xs) - min(xs)) * MM, (max(ys) - min(ys)) * MM,
                     (max(zs) - min(zs)) * MM)


# ── CUTOUTS FROM THE GEOMETRY ───────────────────────────────────────────────

def empty_boxes(loops, xmin, xmax, ymin, ymax, step):
    """The empty areas inside a rectangle, given the outlines of a face as
    loops of (x, y) points (outer boundary and holes, in any order; a point is
    solid when it is inside an odd number of loops). Returns a list of dicts
    x0, x1, y0, y1 (the bounding box of one connected empty area, snapped to the
    outline) and touch (the sides of the rectangle it reaches: l r b t)."""
    nx = max(1, int(round((xmax - xmin) / step)))
    ny = max(1, int(round((ymax - ymin) / step)))
    dx, dy = (xmax - xmin) / nx, (ymax - ymin) / ny
    edges = []
    for lp in loops:
        n = len(lp)
        for i in range(n):
            a, b = lp[i], lp[(i + 1) % n]
            if a[1] != b[1]:
                edges.append((a, b))
    empty = []
    for j in range(ny):
        y = ymin + (j + 0.5) * dy
        xs = []
        for a, b in edges:
            if (a[1] <= y < b[1]) or (b[1] <= y < a[1]):
                xs.append(a[0] + (y - a[1]) * (b[0] - a[0]) / (b[1] - a[1]))
        xs.sort()
        row = [True] * nx
        for k in range(0, len(xs) - 1, 2):
            lo = int(round((xs[k] - xmin) / dx - 0.5))
            hi = int(round((xs[k + 1] - xmin) / dx - 0.5))
            for i in range(max(lo, 0), min(hi, nx - 1) + 1):
                row[i] = False
        empty.append(row)
    seen = [[False] * nx for _ in range(ny)]
    snapx = [pt[0] for lp in loops for pt in lp]
    snapy = [pt[1] for lp in loops for pt in lp]
    out = []
    for j in range(ny):
        for i in range(nx):
            if not empty[j][i] or seen[j][i]:
                continue
            stack, cells = [(i, j)], []
            seen[j][i] = True
            while stack:
                a, b = stack.pop()
                cells.append((a, b))
                for c, d in ((a + 1, b), (a - 1, b), (a, b + 1), (a, b - 1)):
                    if 0 <= c < nx and 0 <= d < ny and empty[d][c] and not seen[d][c]:
                        seen[d][c] = True
                        stack.append((c, d))
            ia = [c[0] for c in cells]
            jb = [c[1] for c in cells]
            x0, x1 = xmin + min(ia) * dx, xmin + (max(ia) + 1) * dx
            y0, y1 = ymin + min(jb) * dy, ymin + (max(jb) + 1) * dy
            if (x1 - x0) * (y1 - y0) < 4 * dx * dy:
                continue                    # a sliver of rounding, not an opening
            sn = lambda v, tol, snap: min([w for w in snap if abs(w - v) <= tol] or [v], key=lambda w: abs(w - v))
            tx, ty = dx * 3.0, dy * 3.0
            touch = u""
            touch += u"l" if min(ia) == 0 else u""
            touch += u"r" if max(ia) == nx - 1 else u""
            touch += u"b" if min(jb) == 0 else u""
            touch += u"t" if max(jb) == ny - 1 else u""
            ex_, ey_ = dx * 4.0, dy * 4.0
            own = None
            for lp in loops:                # a hole's own outline gives its exact extent
                lx, ly = [q[0] for q in lp], [q[1] for q in lp]
                if min(lx) >= x0 - ex_ and max(lx) <= x1 + ex_ and min(ly) >= y0 - ey_ and max(ly) <= y1 + ey_:
                    x0, x1, y0, y1 = min(lx), max(lx), min(ly), max(ly)
                    own = lp
                    break
            if own is not None and not touch:
                # keep the real shape unless it is just the box
                a_ = abs(sum(own[k][0] * own[(k + 1) % len(own)][1] - own[(k + 1) % len(own)][0] * own[k][1] for k in range(len(own)))) / 2.0
                if a_ >= 0.98 * (x1 - x0) * (y1 - y0):
                    own = None
            else:
                own = None
            out.append({"x0": sn(x0, tx, snapx), "x1": sn(x1, tx, snapx), "y0": sn(y0, ty, snapy), "y1": sn(y1, ty, snapy),
                        "touch": touch, "loop": own})
    return out


def _face_loops(face, to_xy):
    loops = []
    for cl in face.GetEdgesAsCurveLoops():
        pts = []
        for c in cl:
            if isinstance(c, DB.Arc):
                n = 48
                pts.extend(to_xy(c.Evaluate(i / float(n), True)) for i in range(n))
            else:
                pts.extend(to_xy(q) for q in list(c.Tessellate())[:-1])
        if len(pts) > 2:
            loops.append(pts)
    return loops


def spans(poly, pos, axis, lo, hi):
    """Where a line across a wall outline (polygon of (x, z), None = rectangle lo..hi) is inside it:
    axis "x" gives the z spans of the vertical line at x=pos, axis "z" the x spans at z=pos."""
    if not poly:
        return [(lo, hi)]
    i, j = (0, 1) if axis == u"x" else (1, 0)
    pos = pos + 1e-3
    cuts = []
    n = len(poly)
    for k in range(n):
        a, b = poly[k], poly[(k + 1) % n]
        if (a[i] <= pos < b[i]) or (b[i] <= pos < a[i]):
            cuts.append(a[j] + (pos - a[i]) * (b[j] - a[j]) / (b[i] - a[i]))
    cuts.sort()
    return [(cuts[k], cuts[k + 1]) for k in range(0, len(cuts) - 1, 2) if cuts[k + 1] - cuts[k] > 1.0]


def simplify(poly):
    """Whole-mm points with repeated and in-line points dropped, as [[x, y], ...]."""
    pts = []
    for x, y in poly:
        q = [int(round(x)), int(round(y))]
        if not pts or pts[-1] != q:
            pts.append(q)
    if len(pts) > 1 and pts[0] == pts[-1]:
        pts.pop()
    out = []
    n = len(pts)
    for i in range(n):
        a, b, c = pts[i - 1], pts[i], pts[(i + 1) % n]
        if (b[0] - a[0]) * (c[1] - b[1]) - (b[1] - a[1]) * (c[0] - b[0]) != 0:
            out.append(b)
    return out


def inside(poly, x, y):
    """Is the point inside the polygon (None = anywhere)?"""
    if not poly:
        return True
    c = False
    n = len(poly)
    for k in range(n):
        a, b = poly[k], poly[(k + 1) % n]
        if (a[1] > y) != (b[1] > y) and x < a[0] + (y - a[1]) * (b[0] - a[0]) / (b[1] - a[1]):
            c = not c
    return c


def outline(doc, wall, frame):
    """The wall's outer outline as a polygon of (x, z) mm in the wall's frame, or None when it
    is a plain rectangle (or cannot be read). Holes and cutouts inside are not part of it."""
    best = None
    for sol in _solids(wall):
        for f in sol.Faces:
            if isinstance(f, DB.PlanarFace) and abs(f.FaceNormal.DotProduct(frame.uy)) >= 0.99:
                if best is None or f.Area > best.Area:
                    best = f
    if best is None:
        return None

    def to_xy(q):
        x, _y, z = frame.to_frame(q)
        return (x, z)
    loops = _face_loops(best, to_xy)
    if not loops:
        return None

    def area(lp):
        return abs(sum(lp[k][0] * lp[(k + 1) % len(lp)][1] - lp[(k + 1) % len(lp)][0] * lp[k][1] for k in range(len(lp)))) / 2.0
    poly = max(loops, key=area)
    if area(poly) >= 0.995 * frame.length * frame.height:
        return None
    return poly


def _cutout_items(doc, wall, frame, step=None):
    """The openings cut in the wall's own shape, as [(x0, x1, z0, z1)] in mm in
    the wall's frame: doors, windows, wall openings and any edited profile.
    Areas that reach the top of the wall are a changed outline (a gable, a
    step), not an opening, and are left out. Returns None when the wall has
    no side face to read."""
    best = None
    for sol in _solids(wall):
        for f in sol.Faces:
            if not isinstance(f, DB.PlanarFace):
                continue
            n = f.FaceNormal
            if abs(n.DotProduct(frame.uy)) < 0.99:
                continue
            if best is None or f.Area > best.Area:
                best = f
    if best is None:
        return None
    L, H = frame.length, frame.height

    def to_xy(q):
        x, _y, z = frame.to_frame(q)
        return (x, z)
    loops = _face_loops(best, to_xy)
    if not loops:
        return None
    st = step or max(5.0, min(L, H) / 250.0)
    out = []
    for b in empty_boxes(loops, -L / 2.0, L / 2.0, 0.0, H, st):
        if u"t" in b["touch"]:
            continue
        out.append(b)
    return out


def cutouts(doc, wall, frame, step=None):
    items = _cutout_items(doc, wall, frame, step)
    if items is None:
        return None
    return sorted((b["x0"], b["x1"], b["y0"], b["y1"]) for b in items)


def hole_polys(doc, wall, frame):
    """Cutouts that are not boxes (circles, triangles, any shape): {(x0, x1, z0, z1): [(x, z), ...]},
    the polygon in the wall's frame (x from the wall's centre)."""
    out = {}
    try:
        items = _cutout_items(doc, wall, frame) or []
    except Exception:
        items = []
    for b in items:
        if b.get("loop"):
            out[(round(b["x0"], 1), round(b["x1"], 1), round(b["y0"], 1), round(b["y1"], 1))] = b["loop"]
    return out


def openings(doc, wall, frame):
    """The wall's openings as [(x0, x1, z0, z1)] in mm: doors, windows and
    wall openings cut in it, each as its bounding box in the wall's frame."""
    out = []
    try:
        geo = cutouts(doc, wall, frame)
    except Exception:
        geo = None
    if geo:
        out.extend(geo)
    try:
        ids = wall.FindInserts(True, True, False, False)
    except Exception:
        return sorted(out)
    for i in ids:
        el = doc.GetElement(i)
        bb = el.get_BoundingBox(None) if el is not None else None
        if bb is None:
            continue
        xs, zs = [], []
        for x in (bb.Min.X, bb.Max.X):
            for y in (bb.Min.Y, bb.Max.Y):
                for z in (bb.Min.Z, bb.Max.Z):
                    px, _py, pz = frame.to_frame(DB.XYZ(x, y, z))
                    xs.append(px)
                    zs.append(pz)
        x0, x1 = max(min(xs), -frame.length / 2.0), min(max(xs), frame.length / 2.0)
        z0, z1 = max(min(zs), 0.0), min(max(zs), frame.height)
        if x1 - x0 > 1.0 and z1 - z0 > 1.0:
            if not any(x0 < g[1] and x1 > g[0] and z0 < g[3] and z1 > g[2] for g in (geo or [])):
                out.append((x0, x1, z0, z1))
    return sorted(out)


def joins(doc, wall, frame):
    """Walls joined to this wall's two ends: {0: [...], 1: [...]} (0 the end
    at the left of the frame, 1 the right), each item (kind, dx, dy, t)
    where kind is "corner" (the other wall ends here and leaves in the
    direction dx, dy) or "tee" (it passes through; two items, one each way)
    and t is that wall's thickness in mm."""
    out = {0: [], 1: []}
    curve = wall.Location.Curve
    loc = wall.Location
    base = curve.GetEndPoint(0)
    forward = (curve.GetEndPoint(1) - base).DotProduct(frame.ux) > 0
    for end in (0, 1):
        side = (end if forward else 1 - end)
        try:
            others = loc.get_ElementsAtJoin(end)
        except Exception:
            continue
        if others is None:
            continue
        here = curve.GetEndPoint(end)
        for other in others:
            if not isinstance(other, DB.Wall) or other.Id == wall.Id:
                continue
            oc = getattr(other.Location, "Curve", None)
            if not isinstance(oc, DB.Line):
                continue
            t = other.Width * MM
            a, b = oc.GetEndPoint(0), oc.GetEndPoint(1)
            if a.DistanceTo(here) < 0.05 or b.DistanceTo(here) < 0.05:
                away = (b - a) if a.DistanceTo(here) < b.DistanceTo(here) else (a - b)
                away = DB.XYZ(away.X, away.Y, 0).Normalize()
                out[side].append((u"corner", away.DotProduct(frame.ux), away.DotProduct(frame.uy), t))
            else:
                d = DB.XYZ(b.X - a.X, b.Y - a.Y, 0).Normalize()
                for s in (1, -1):
                    out[side].append((u"tee", s * d.DotProduct(frame.ux), s * d.DotProduct(frame.uy), t))
    return out


# ── REVIT: making the bars ─────────────────────────────────────────────────

def bar(doc, host, bar_type, points, normal, end_hook=None, end_orient=None):
    """One bar through `points` (XYZ, two or more, in one plane whose
    normal is `normal`), no hook unless `end_hook` (a Standard hook type at
    the last point, turning `end_orient`). Returns the Rebar."""
    lines = [DB.Line.CreateBound(points[i], points[i + 1]) for i in range(len(points) - 1)]
    L = RebarHookOrientation.Left
    return Rebar.CreateFromCurves(doc, RebarStyle.Standard, bar_type, None, end_hook, host, normal,
                                  _curves(lines), L, end_orient or L, True, True)


def layout_set(rebar, normal, direction, n, span_mm):
    """Lay a bar out as `n` bars over `span_mm` along `direction`, which
    must be the bar's normal or its opposite (a set runs along the normal)."""
    if n <= 1:
        return
    acc = rebar.GetShapeDrivenAccessor()
    acc.SetLayoutAsFixedNumber(int(n), _ft(span_mm), normal.DotProduct(direction) > 0, True, True)


def runs(items):
    """Group a list of (position, key) into runs of equal consecutive keys:
    [(first position, last position, count, key)]. A run is what one bar
    laid out as a set can make."""
    out = []
    for pos, key in items:
        if out and out[-1][3] == key:
            out[-1][1] = pos
            out[-1][2] += 1
        else:
            out.append([pos, pos, 1, key])
    return [tuple(r) for r in out]


import System
KEY_GUID = System.Guid("6f1d3b52-8a47-4c0e-9b6a-43d5e2c7a143")   # the hidden "S43 Key" shared parameter (s43_key.py)


def tag_bar(rebar, tag):
    """Mark a bar as made by a tool, in the hidden S43 Key parameter (Comments stays free for users)."""
    p = rebar.get_Parameter(KEY_GUID)
    if p is not None and not p.IsReadOnly:
        p.Set(tag)


def tagged_bars(doc, host, tag):
    """The bars on a host that carry `tag` in their S43 Key (or, from older versions, in their Comments)."""
    data = RebarHostData.GetRebarHostData(host)
    out = []
    if data is not None:
        for b in data.GetRebarsInHost():
            p = b.get_Parameter(KEY_GUID)
            old = b.get_Parameter(DB.BuiltInParameter.ALL_MODEL_INSTANCE_COMMENTS)
            if (p is not None and p.AsString() == tag) or (old is not None and old.AsString() == tag):
                out.append(b)
    return out


def remove_bars(doc, host, tag, everything=False):
    """Delete the bars a tool made on a wall (all bars when `everything`).
    Needs an open transaction. Returns how many sets went."""
    if everything:
        data = RebarHostData.GetRebarHostData(host)
        bars = list(data.GetRebarsInHost()) if data is not None else []
    else:
        bars = tagged_bars(doc, host, tag)
    for b in bars:
        doc.Delete(b.Id)
    return len(bars)


def _cover_type(doc, mm):
    for c in DB.FilteredElementCollector(doc).OfClass(RebarCoverType):
        if abs(c.CoverDistance * MM - mm) < 0.01:
            return c
    return RebarCoverType.Create(doc, u"Wall Rebar Cover {0:g}".format(round(mm, 1)), _ft(mm))


def set_covers(doc, wall, faces_mm, other_mm):
    """Give the wall the covers its bars are set out to (both faces
    `faces_mm`, edges `other_mm`)."""
    for bip, mm in ((DB.BuiltInParameter.CLEAR_COVER_EXTERIOR, faces_mm),
                    (DB.BuiltInParameter.CLEAR_COVER_INTERIOR, faces_mm),
                    (DB.BuiltInParameter.CLEAR_COVER_OTHER, other_mm)):
        p = wall.get_Parameter(bip)
        if p is not None and not p.IsReadOnly:
            cover = _cover_type(doc, mm)
            if p.AsElementId() != cover.Id:
                p.Set(cover.Id)
