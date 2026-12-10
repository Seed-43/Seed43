# -*- coding: utf-8 -*-
"""
Terrain geometry for Terrain Shape and Terrain Fill (3D Tools), with no
picking, so it can be tested on its own.

Shapes a Toposolid with its shape editor from three kinds of input:
  high lines   the terrain keeps its current height along these, so the
               ground above the cut is left as it is.
  low lines    the plan path of the bottom of the cut. Their height is not
               used: it comes from the level points.
  level points the ground level at each spot (e.g. on each pile). The low
               line takes its height from them, interpolated along it.

High and low lines get split lines along them so the cut stays crisp.
Existing interior points of the terrain inside the shaped area are removed
first, so old survey points don't leave bumps in the new surface.
"""
import io
import math
import os

import clr

from pyrevit import DB

MM = 304.8
SPACING = 1000.0 / MM      # ft between points added along a line
SAME_POINT = 5.0 / MM      # ft: closer than this in plan counts as the same


# ── RUN LOG ──────────────────────────────────────────────────────────────────

class RunLog(object):
    """What one run of a terrain tool picked, worked out and changed, for
    diagnosing problems. save() appends it to the log file, which is trimmed
    to its last MAX_BYTES so it never grows without end. Points are written
    in mm, model coordinates."""

    MAX_BYTES = 512 * 1024

    def __init__(self, tool, path):
        import datetime
        self.path = path
        self.lines = []
        self.line(u"")
        self.line(u"===== {0}  {1} =====".format(
            tool, datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")))

    def line(self, text):
        self.lines.append(u"{0}".format(text))

    @staticmethod
    def pt(p):
        if p is None:
            return u"None"
        return u"({0:.0f}, {1:.0f}, {2:.0f})".format(p.X * MM, p.Y * MM, p.Z * MM)

    @staticmethod
    def mm(z):
        return u"None" if z is None else u"{0:.0f}".format(z * MM)

    def save(self):
        """Append to the file. Never raises: a log must not break a run."""
        try:
            old = u""
            if os.path.isfile(self.path):
                with io.open(self.path, encoding="utf-8") as f:
                    old = f.read()
                if len(old) > self.MAX_BYTES:
                    old = old[-self.MAX_BYTES:]
            with io.open(self.path, "w", encoding="utf-8") as f:
                f.write(old + u"\n".join(self.lines) + u"\n")
        except Exception:
            pass


class _NullLog(object):
    """Stands in when no log is wanted (tests)."""
    def line(self, text):
        pass
    pt = staticmethod(RunLog.pt)
    mm = staticmethod(RunLog.mm)


NULL_LOG = _NullLog()


def describe(doc, ref):
    """One line naming the element a reference was picked on."""
    try:
        el = doc.GetElement(ref)
        cat = el.Category.Name if el.Category is not None else u"-"
        return u"id {0}, {1}, {2}".format(el.Id.Value, cat, type(el).__name__)
    except Exception as ex:
        return u"(could not read element: {0})".format(ex)


# ── INPUT ────────────────────────────────────────────────────────────────────

def ref_geometry(doc, ref, log=NULL_LOG):
    """A picked reference as a DB.Curve (an edge, grid, reference plane or
    line) or an XYZ (a face, or an edge that is a point in plan).

    Edges of family instances can come back in the family's own coordinates;
    they are moved to the model when that brings them to the clicked point
    (same as Slab Slope)."""
    el = doc.GetElement(ref)
    hit = ref.GlobalPoint
    curve = None
    if isinstance(el, DB.Grid):
        curve = el.Curve
    elif isinstance(el, DB.ReferencePlane):
        curve = DB.Line.CreateBound(el.BubbleEnd, el.FreeEnd)
    elif isinstance(el, DB.CurveElement):
        curve = el.GeometryCurve
    else:
        try:
            geo = el.GetGeometryObjectFromReference(ref)
        except Exception:
            geo = None
        if isinstance(geo, DB.Edge):
            curve = geo.AsCurve()
        elif isinstance(geo, DB.Curve):
            curve = geo
        if (curve is not None and hit is not None and
                isinstance(el, DB.Instance) and curve.Distance(hit) > 0.01):
            moved = curve.CreateTransformed(el.GetTotalTransform())
            if moved.Distance(hit) < curve.Distance(hit):
                curve = moved
    head = u"  pick: {0}, clicked {1}: ".format(describe(doc, ref), log.pt(hit))
    if curve is None or not curve.IsBound:
        log.line(head + u"no line there, used as a point")
        return hit
    a, b = curve.GetEndPoint(0), curve.GetEndPoint(1)
    if isinstance(curve, DB.Line) and math.hypot(b.X - a.X, b.Y - a.Y) < SAME_POINT:
        log.line(head + u"vertical edge, used as a point")
        return hit if hit is not None else a      # vertical edge: a point
    log.line(head + u"{0} {1} -> {2}, length {3:.0f}".format(
        type(curve).__name__, log.pt(a), log.pt(b), curve.Length * MM))
    return curve


def sample(geom, spacing=SPACING):
    """Points along a curve, ends included, at most `spacing` apart; a point
    is returned as itself."""
    if isinstance(geom, DB.XYZ):
        return [geom]
    n = max(1, int(math.ceil(geom.Length / spacing)))
    return [geom.Evaluate(float(i) / n, True) for i in range(n + 1)]


# ── LOW LEVEL ALONG THE LOW LINE ─────────────────────────────────────────────

class LowProfile(object):
    """The ground level along the low line, from the level points.

    Positions are measured along one straight axis fitted to the low line
    (its two farthest-apart sample points), so a run of several picked
    edges needs no chaining. Between level points the height is linear;
    beyond the first and last it stays at their height."""

    def __init__(self, low_points, level_points):
        if not level_points:
            raise ValueError(u"Pick at least one level point.")
        pts = list(low_points) + list(level_points)
        a, b, best = pts[0], pts[0], -1.0
        for p in pts:                       # farthest pair, O(n^2), n small
            for q in pts:
                d = (p.X - q.X) ** 2 + (p.Y - q.Y) ** 2
                if d > best:
                    a, b, best = p, q, d
        length = math.sqrt(best)
        if length < SAME_POINT:
            self.origin, self.dx, self.dy = a, 1.0, 0.0
        else:
            self.origin = a
            self.dx, self.dy = (b.X - a.X) / length, (b.Y - a.Y) / length
        self.stations = sorted((self.u(p), p.Z) for p in level_points)

    def u(self, p):
        return (p.X - self.origin.X) * self.dx + (p.Y - self.origin.Y) * self.dy

    def z_at(self, p):
        u = self.u(p)
        st = self.stations
        if u <= st[0][0]:
            return st[0][1]
        if u >= st[-1][0]:
            return st[-1][1]
        for (u0, z0), (u1, z1) in zip(st, st[1:]):
            if u0 <= u <= u1:
                if u1 - u0 < 1e-9:
                    return z1
                return z0 + (z1 - z0) * (u - u0) / (u1 - u0)
        return st[-1][1]


# ── PLAN AREA ────────────────────────────────────────────────────────────────

def _hull(points):
    """Convex hull in plan (monotone chain), as [(x, y)] counter-clockwise."""
    pts = sorted(set((round(p.X, 6), round(p.Y, 6)) for p in points))
    if len(pts) < 3:
        return pts

    def cross(o, a, b):
        return (a[0] - o[0]) * (b[1] - o[1]) - (a[1] - o[1]) * (b[0] - o[0])
    lower, upper = [], []
    for p in pts:
        while len(lower) >= 2 and cross(lower[-2], lower[-1], p) <= 0:
            lower.pop()
        lower.append(p)
    for p in reversed(pts):
        while len(upper) >= 2 and cross(upper[-2], upper[-1], p) <= 0:
            upper.pop()
        upper.append(p)
    return lower[:-1] + upper[:-1]


def _inside(hull, p):
    if len(hull) < 3:
        return False
    for i in range(len(hull)):
        (x0, y0), (x1, y1) = hull[i], hull[(i + 1) % len(hull)]
        if (x1 - x0) * (p.Y - y0) - (y1 - y0) * (p.X - x0) < 0:
            return False
    return True


# ── SHAPE ────────────────────────────────────────────────────────────────────

def _top_faces(toposolid):
    opts = DB.Options()
    opts.ComputeReferences = False
    faces = []
    for g in toposolid.get_Geometry(opts):
        solids = [g] if isinstance(g, DB.Solid) else []
        if isinstance(g, DB.GeometryInstance):
            solids = [s for s in g.GetInstanceGeometry() if isinstance(s, DB.Solid)]
        for s in solids:
            for f in s.Faces:
                try:
                    n = f.ComputeNormal(DB.UV(0.5, 0.5))
                except Exception:
                    continue
                if n.Z > 0.05:
                    # Plan extent from its mesh, so ground_z only tests the
                    # few faces under a point instead of all of them.
                    try:
                        verts = list(f.Triangulate().Vertices)
                    except Exception:
                        verts = []
                    if verts:
                        box = (min(v.X for v in verts), max(v.X for v in verts),
                               min(v.Y for v in verts), max(v.Y for v in verts))
                    else:
                        box = None
                    faces.append((f, box))
    return faces


def ground_z(faces, p):
    """The terrain's current top height at p in plan, or None if p is off
    the terrain: the highest top face a vertical line through p hits."""
    line = DB.Line.CreateBound(DB.XYZ(p.X, p.Y, p.Z + 3000.0),
                               DB.XYZ(p.X, p.Y, p.Z - 3000.0))
    best = None
    tol = SAME_POINT
    for f, box in faces:
        if box is not None and not (box[0] - tol <= p.X <= box[1] + tol and
                                    box[2] - tol <= p.Y <= box[3] + tol):
            continue
        # IronPython picks the overload without the out argument unless a
        # Reference is passed: plain f.Intersect(line) only says "Disjoint".
        ref = clr.Reference[DB.IntersectionResultArray]()
        try:
            f.Intersect(line, ref)
        except Exception:
            continue
        results = ref.Value
        if results is None:
            continue
        for i in range(results.Size):
            z = results.get_Item(i).XYZPoint.Z
            if best is None or z > best:
                best = z
    return best


def level_point(doc, ref):
    """A picked LEVEL point: on a circular edge (the rim of a pile step)
    the circle's centre at that height, so the level sits on the pile's
    centre; on any other edge the clicked point on it."""
    el = doc.GetElement(ref)
    hit = ref.GlobalPoint
    try:
        geo = el.GetGeometryObjectFromReference(ref)
    except Exception:
        geo = None
    curve = geo.AsCurve() if isinstance(geo, DB.Edge) else (
        geo if isinstance(geo, DB.Curve) else None)
    if isinstance(curve, DB.Arc):
        if (hit is not None and isinstance(el, DB.Instance) and
                curve.Distance(hit) > 0.01):
            moved = curve.CreateTransformed(el.GetTotalTransform())
            if moved.Distance(hit) < curve.Distance(hit):
                curve = moved
        return curve.Center
    return hit


class Plan(object):
    """Every point to add, worked out before anything is changed.

    High line: by default the terrain keeps the height it has now along it,
    so the ground above the cut is untouched; with high_z (model Z, e.g. a
    level's ProjectElevation plus an offset) it is set to that height
    instead. Low line: the bottom of the cut, its height sloping between
    the level points. Level points: set as picked."""

    def __init__(self, toposolid, high, low, levels, spacing=SPACING,
                 high_z=None, log=NULL_LOG):
        if not high:
            raise ValueError(u"Pick at least one HIGH line.")
        if not low:
            raise ValueError(u"Pick at least one LOW line.")
        faces = _top_faces(toposolid)
        self.high_runs = []
        self.high_off = 0
        for g in high:
            run = []
            for p in sample(g, spacing):
                z = ground_z(faces, p)
                if z is None:
                    self.high_off += 1
                else:
                    run.append(DB.XYZ(p.X, p.Y, z if high_z is None else high_z))
            if run:
                self.high_runs.append(run)
        log.line(u"High line: {0} points, {1} off the terrain, height {2}".format(
            sum(len(r) for r in self.high_runs), self.high_off,
            u"kept from the ground" if high_z is None else log.mm(high_z)))
        for run in self.high_runs:
            log.line(u"  high Z mm: " + u", ".join(log.mm(p.Z) for p in run))
        if not self.high_runs:
            raise ValueError(u"The HIGH line is not over the terrain.")
        low_runs_flat = [sample(g, spacing) for g in low]
        self.profile = LowProfile([p for r in low_runs_flat for p in r], levels)
        lift = lambda p: DB.XYZ(p.X, p.Y, self.profile.z_at(p))
        self.low_runs = [[lift(p) for p in run] for run in low_runs_flat]
        self.levels = list(levels)
        self.extras = []
        log.line(u"Level points ({0}): {1}".format(
            len(self.levels), u", ".join(log.pt(p) for p in self.levels)))
        for run in self.low_runs:
            log.line(u"  low Z mm: " + u", ".join(log.mm(p.Z) for p in run))

    def all_points(self):
        pts = [p for r in self.high_runs for p in r]
        pts += [p for r in self.low_runs for p in r]
        return pts + self.levels


def _same(a, b):
    return abs(a.X - b.X) < SAME_POINT and abs(a.Y - b.Y) < SAME_POINT


def apply_plan(toposolid, plan, clear_inside=True, log=NULL_LOG):
    """Change the toposolid (call inside a transaction). Returns a report."""
    editor = toposolid.GetSlabShapeEditor()
    if not editor.IsEnabled:
        editor.Enable()
    report = {'removed': 0, 'added': 0, 'outside': 0, 'creases': 0}
    log.line(u"Terrain id {0}: {1} shape points before".format(
        toposolid.Id.Value, editor.SlabShapeVertices.Size))

    if clear_inside:
        hull = _hull(plan.all_points())
        for v in list(editor.SlabShapeVertices):
            if str(v.VertexType) != 'Interior' or not _inside(hull, v.Position):
                continue
            try:
                editor.DeletePoint(v)
                report['removed'] += 1
            except Exception as ex:
                log.line(u"  could not remove old point {0}: {1}".format(
                    log.pt(v.Position), ex))

    def add(p):
        for v in editor.SlabShapeVertices:
            if _same(v.Position, p):
                if abs(v.Position.Z - p.Z) < SAME_POINT:
                    return v
                # An old point where a new one goes: replace it.
                try:
                    editor.DeletePoint(v)
                except Exception:
                    return v
                break
        try:
            v = editor.AddPoint(p)
        except Exception as ex:
            log.line(u"  AddPoint {0} failed: {1}".format(log.pt(p), ex))
            v = None
        if v is None:
            report['outside'] += 1
            log.line(u"  point not added (outside the terrain?): {0}".format(log.pt(p)))
        else:
            report['added'] += 1
        return v

    def crease(run):
        verts = [add(p) for p in run]
        for a, b in zip(verts, verts[1:]):
            if a is None or b is None:
                continue
            try:
                editor.AddSplitLine(a, b)
                report['creases'] += 1
            except Exception as ex:
                log.line(u"  crease {0} -> {1} failed: {2}".format(
                    log.pt(a.Position), log.pt(b.Position), ex))

    for run in plan.high_runs:
        crease(run)
    for run in plan.low_runs:
        crease(run)
    for p in plan.levels + plan.extras:
        add(p)
    log.line(u"Result: {0}".format(report))
    return report


# ── FILL ─────────────────────────────────────────────────────────────────────

class Fill(object):
    """Fill the terrain flat, from a clicked point, up to edges that act as
    walls (Terrain Fill).

    Every point on the fill side of the picked edges (the side of the
    click), within `reach` of them, whose ground is below the fill height
    is raised to it: holes and low pockets included. Ground already higher
    is left alone, and the other side of the edges is not touched. The height is level_z (a model Z) if given, otherwise the height
    of the nearest edge, so sloping edges give a sloping fill. It only ever
    raises the terrain."""

    REACH = 10000.0 / MM      # ft: never fill further out than this
    WALL_GAP = 25.0 / MM      # ft: the two wall lines sit this far each side
    CLOSE_GAP = 1500.0 / MM   # ft: an edge end this close to another edge is
                              # a corner joint (see _on_fill_side)
    SEED_SEARCH = 5000.0 / MM # ft: how far from the click to look for low ground

    FILL_SPACING = 500.0 / MM   # ft: fill grid, finer than the line spacing

    def __init__(self, toposolid, edges, side_point, level_z=None,
                 reach=None, spacing=None, log=NULL_LOG):
        spacing = self.FILL_SPACING if spacing is None else spacing
        if not edges:
            raise ValueError(u"Pick at least one edge.")
        self.faces = _top_faces(toposolid)
        self.level_z = level_z
        self.reach = self.REACH if reach is None else reach
        self.spacing = spacing
        self.edge_runs = [sample(g, spacing) for g in edges
                          if not isinstance(g, DB.XYZ)]
        if not self.edge_runs:
            raise ValueError(u"Pick edges or lines, not points.")
        if level_z is not None:
            self.edge_runs = [[DB.XYZ(p.X, p.Y, level_z) for p in run]
                              for run in self.edge_runs]
        # Edges as plan segments, for heights, sides and as walls the fill
        # can't step across. seg_info: (edge index, is first, is last).
        self.segs = []
        self.seg_info = []
        lines = [g for g in edges if not isinstance(g, DB.XYZ)]
        for k, g in enumerate(lines):
            run = sample(g, spacing / 4.0)
            pairs = [(a, b) for a, b in zip(run, run[1:])
                     if math.hypot(b.X - a.X, b.Y - a.Y) > 1e-6]
            for n, (a, b) in enumerate(pairs):
                self.segs.append((a, b))
                self.seg_info.append((k, n == 0, n == len(pairs) - 1))
        self.walls = list(self.segs)
        # Which edges each edge end meets (within CLOSE_GAP in plan): at such
        # a joint the corner belongs to the neighbouring edge's side, so the
        # fill can get into a corner the picked edges form together.
        self.joints = {}
        for k, g in enumerate(lines):
            for end in (0, 1):
                e = g.GetEndPoint(end)
                near = []
                for j, h in enumerate(lines):
                    if j == k:
                        continue
                    q = h.Project(DB.XYZ(e.X, e.Y, h.Evaluate(0.5, True).Z))
                    if q is not None and math.hypot(q.XYZPoint.X - e.X,
                                                    q.XYZPoint.Y - e.Y) < self.CLOSE_GAP:
                        near.append(j)
                self.joints[(k, end)] = near
        # Which side of each edge the click is on: a filled point must be
        # on that side of its nearest edge, so the fill can't wrap round the
        # open end of a wall into the ground in front of it.
        self.click_side = [self._side(a, b, side_point) for a, b in self.segs]
        self.log = log
        self.stats = {'needs fill': 0, 'too far from the edges': 0,
                      'other side of its nearest edge': 0, 'off the terrain': 0,
                      'ground already at or above the fill': 0,
                      'step blocked by an edge': 0}
        log.line(u"Fill level: {0}".format(
            u"each edge's own height" if level_z is None else log.mm(level_z) + u" mm"))
        log.line(u"Edges: {0} picked, {1} plan segments".format(
            len(edges), len(self.segs)))
        log.line(u"Click on the terrain: {0}, terrain there {1} mm".format(
            log.pt(side_point), log.mm(ground_z(self.faces, side_point))))
        self.points = self._flood(side_point)
        self._wall_lines()
        log.line(u"Fill area: {0} grid cells of {1:.0f} mm".format(
            len(self.region), spacing * MM))
        log.line(u"Wall lines: {0} fill points, {1} kept-ground points, "
                 u"{2:.0f} mm either side of the edges".format(
                     sum(len(r) for r in self.fill_runs),
                     sum(len(r) for r in self.keep_runs), self.WALL_GAP * MM))
        for k in sorted(self.stats):
            log.line(u"  cells checked, {0}: {1}".format(k, self.stats[k]))

    @staticmethod
    def _side(a, b, p):
        return (b.X - a.X) * (p.Y - a.Y) - (b.Y - a.Y) * (p.X - a.X) > 0

    def _foot(self, p, idx):
        """(distance, t) from p to segment idx, t clamped to 0..1."""
        a, b = self.segs[idx]
        dx, dy = b.X - a.X, b.Y - a.Y
        l2 = dx * dx + dy * dy
        t = max(0.0, min(1.0, ((p.X - a.X) * dx + (p.Y - a.Y) * dy) / l2))
        return math.hypot(p.X - a.X - dx * t, p.Y - a.Y - dy * t), t

    def _on_fill_side(self, p, i=None):
        """True if p is on the click's side of its nearest edge.

        Beside an edge that is plain. Past the END of an edge: if another
        picked edge meets that end (a corner), the side of that neighbouring
        edge decides, so the corner they form together can be filled; past
        a free end nothing is filled, so the fill stays alongside the picked
        edges and can't wrap round them."""
        if i is None:
            i = self._nearest(p)[2]
        a, b = self.segs[i]
        _d, t = self._foot(p, i)
        k, first, last = self.seg_info[i]
        end = 0 if (first and t <= 0.0) else (1 if (last and t >= 1.0) else None)
        if end is not None:
            if not self.joints.get((k, end)):
                return False       # past a free end: not beside any edge
            others = [n for n, info in enumerate(self.seg_info)
                      if info[0] in self.joints[(k, end)]]
            j = min(others, key=lambda n: self._foot(p, n)[0])
            ja, jb = self.segs[j]
            return self._side(ja, jb, p) == self.click_side[j]
        return self._side(a, b, p) == self.click_side[i]

    # -- heights --------------------------------------------------------------

    def _nearest(self, p):
        """(plan distance, edge Z there, segment index) of the nearest edge."""
        best = None
        for i, (a, b) in enumerate(self.segs):
            dx, dy = b.X - a.X, b.Y - a.Y
            l2 = dx * dx + dy * dy
            t = max(0.0, min(1.0, ((p.X - a.X) * dx + (p.Y - a.Y) * dy) / l2))
            d = math.hypot(p.X - a.X - dx * t, p.Y - a.Y - dy * t)
            if best is None or d < best[0]:
                best = (d, a.Z + (b.Z - a.Z) * t, i)
        return best

    def target_z(self, p):
        if self.level_z is not None:
            return self.level_z
        return self._nearest(p)[1]

    # -- area -----------------------------------------------------------------

    @staticmethod
    def _crosses(p, q, a, b):
        """True if plan segment p-q crosses a-b."""
        def side(o, u, v):
            return (u.X - o.X) * (v.Y - o.Y) - (u.Y - o.Y) * (v.X - o.X)
        d1, d2 = side(a, b, p), side(a, b, q)
        d3, d4 = side(p, q, a), side(p, q, b)
        return (d1 > 0) != (d2 > 0) and (d3 > 0) != (d4 > 0)

    def _blocked(self, p, q):
        for a, b in self.walls:
            if self._crosses(p, q, a, b):
                return True
        return False

    def _cell_xyz(self, c):
        return DB.XYZ(self.x0 + c[0] * self.spacing, self.y0 + c[1] * self.spacing, 0)

    def _cell_of(self, p):
        return (int(round((p.X - self.x0) / self.spacing)),
                int(round((p.Y - self.y0) / self.spacing)))

    def _needs(self, c):
        """The fill point for grid cell c, or None if it needs no fill
        (higher ground, off the terrain, or too far from the edges)."""
        if c in self._cache:
            return self._cache[c]
        p = self._cell_xyz(c)
        out = None
        d, _z, i = self._nearest(p)
        a, b = self.segs[i]
        if d > self.reach:
            why = 'too far from the edges'
        elif not self._on_fill_side(p, i):
            why = 'other side of its nearest edge'
        else:
            z = self.target_z(p)
            ground = ground_z(self.faces, DB.XYZ(p.X, p.Y, z))
            if ground is None:
                why = 'off the terrain'
            elif ground >= z - SAME_POINT:
                why = 'ground already at or above the fill'
            else:
                why = 'needs fill'
                out = DB.XYZ(p.X, p.Y, z)
        self.stats[why] += 1
        self._cache[c] = out
        return out

    def _flood(self, start):
        """The fill area: spread out from the click, one grid cell at a
        time, through ground below the fill level on the fill side of the
        edges, never stepping across an edge. So it runs between the edges
        and the contour where the ground reaches the fill level. Then any
        below-fill pocket the area fully surrounds (a hole) is added too."""
        self._cache = {}
        self.x0, self.y0 = start.X, start.Y
        first = (0, 0)
        if self._needs(first) is None:
            # The click is often right on the contour (ground at the fill
            # level). Search outward from it, ring by ring, for the nearest
            # cell that needs fill and isn't across an edge from the click.
            first = None
            rings = int(self.SEED_SEARCH / self.spacing)
            for r in range(1, rings + 1):
                ring = [(x, y) for x in range(-r, r + 1) for y in range(-r, r + 1)
                        if max(abs(x), abs(y)) == r]
                ring.sort(key=lambda c: c[0] * c[0] + c[1] * c[1])
                for c in ring:
                    if (self._needs(c) is not None and
                            not self._blocked(start, self._cell_xyz(c))):
                        first = c
                        break
                if first is not None:
                    break
            if first is None:
                self.log.line(u"No cell within {0:.0f} mm of the click needs fill: "
                              u"nothing to do. Is the ground there already at or "
                              u"above the fill level, or the click on the wrong "
                              u"side of an edge?".format(self.SEED_SEARCH * MM))
                self.region = set()
                return []
            self.log.line(u"Click is on ground at or above the fill; started "
                          u"from the nearest low cell, {0}".format(
                              self.log.pt(self._cell_xyz(first))))
        region = set([first])
        todo = [first]
        # Diagonal steps too: a thin strip of low ground along a sloping
        # edge only touches corner to corner on the grid, and stepping
        # square-only stopped the fill after a cell or two.
        steps = ((1, 0), (-1, 0), (0, 1), (0, -1),
                 (1, 1), (1, -1), (-1, 1), (-1, -1))
        while todo:
            c = todo.pop()
            pc = self._cell_xyz(c)
            for dx, dy in steps:
                n = (c[0] + dx, c[1] + dy)
                if n in region or self._needs(n) is None:
                    continue
                if self._blocked(pc, self._cell_xyz(n)):
                    self.stats['step blocked by an edge'] += 1
                    continue
                region.add(n)
                todo.append(n)
        holes = self._holes(region)
        self.log.line(u"Fill area from the click: {0} cells, plus {1} cells in "
                      u"holes it surrounds".format(len(region), len(holes)))
        self.region = region | holes
        return [self._cache[c] for c in self.region]

    def _holes(self, region):
        """Below-fill cells completely surrounded by the fill area: every
        cell inside the area's box that can't be reached from the box's
        border without crossing the area. Only cells that need fill."""
        if not region:
            return set()
        xs = [c[0] for c in region]
        ys = [c[1] for c in region]
        x0, x1, y0, y1 = min(xs) - 1, max(xs) + 1, min(ys) - 1, max(ys) + 1
        outside = set()
        todo = []
        for x in range(x0, x1 + 1):
            for y in (y0, y1):
                todo.append((x, y))
        for y in range(y0, y1 + 1):
            for x in (x0, x1):
                todo.append((x, y))
        for c in todo:
            outside.add(c)
        while todo:
            c = todo.pop()
            for dx, dy in ((1, 0), (-1, 0), (0, 1), (0, -1)):
                n = (c[0] + dx, c[1] + dy)
                if (n in outside or n in region or not
                        (x0 <= n[0] <= x1 and y0 <= n[1] <= y1)):
                    continue
                outside.add(n)
                todo.append(n)
        holes = set()
        for x in range(x0, x1 + 1):
            for y in range(y0, y1 + 1):
                c = (x, y)
                if c in region or c in outside:
                    continue
                if self._needs(c) is not None:
                    holes.add(c)
        return holes

    def _wall_lines(self):
        """Two lines along every edge, WALL_GAP either side of it: on the
        fill side at the fill height, on the other side at the ground's
        current height. Both become creases, so the terrain steps up at the
        edge and the low side stays exactly as it was right up to it.
        Worked out now, before anything changes, so 'current' really is."""
        self.fill_runs, self.keep_runs = [], []
        for run in self.edge_runs:
            fill_run, keep_run = [], []
            for p in run:
                d, _z, i = self._nearest(p)
                a, b = self.segs[i]
                dx, dy = b.X - a.X, b.Y - a.Y
                ln = math.hypot(dx, dy)
                nx, ny = -dy / ln, dx / ln          # left of a->b
                if not self.click_side[i]:
                    nx, ny = -nx, -ny               # point to the fill side
                g = self.WALL_GAP
                f = DB.XYZ(p.X + nx * g, p.Y + ny * g, 0)
                fill_run.append(DB.XYZ(f.X, f.Y, self.target_z(p)))
                k = DB.XYZ(p.X - nx * g, p.Y - ny * g, 0)
                kz = ground_z(self.faces, DB.XYZ(k.X, k.Y, self.target_z(p)))
                if kz is not None:
                    keep_run.append(DB.XYZ(k.X, k.Y, kz))
            self.fill_runs.append(fill_run)
            self.keep_runs.append(keep_run)

    def fill_z(self, p):
        """The fill height for an existing terrain point at p, or None when
        p is not in the fill area: its grid cell or a neighbouring one must
        be in it (so low points between grid points are raised too), it
        must be on the fill side of its nearest edge, and not across an
        edge from that cell. Whether it is below the fill is the caller's
        check."""
        c0 = self._cell_of(p)
        near = None
        for dx in (0, 1, -1):
            for dy in (0, 1, -1):
                c = (c0[0] + dx, c0[1] + dy)
                if c in self.region:
                    near = c
                    break
            if near is not None:
                break
        if near is None:
            return None
        d, _z, i = self._nearest(p)
        a, b = self.segs[i]
        if not self._on_fill_side(p, i) or d < self.WALL_GAP * 2:
            return None            # the wall lines handle the edge itself
        if self._blocked(p, self._cell_xyz(near)):
            return None
        return self.target_z(p)


def apply_fill(toposolid, fill, log=NULL_LOG):
    """Raise the terrain (call inside a transaction). Returns a report."""
    editor = toposolid.GetSlabShapeEditor()
    if not editor.IsEnabled:
        editor.Enable()
    report = {'raised': 0, 'added': 0, 'outside': 0, 'creases': 0}
    log.line(u"Terrain id {0}: {1} shape points before".format(
        toposolid.Id.Value, editor.SlabShapeVertices.Size))

    # Old points under the fill: replace them at the fill height.
    for v in list(editor.SlabShapeVertices):
        if str(v.VertexType) != 'Interior':
            continue
        z = fill.fill_z(v.Position)
        if z is None or v.Position.Z >= z - SAME_POINT:
            continue
        p = DB.XYZ(v.Position.X, v.Position.Y, z)
        try:
            editor.DeletePoint(v)
            if editor.AddPoint(p) is not None:
                report['raised'] += 1
        except Exception as ex:
            log.line(u"  could not raise old point {0}: {1}".format(
                log.pt(v.Position), ex))

    def add(p):
        for v in editor.SlabShapeVertices:
            if _same(v.Position, p):
                if abs(v.Position.Z - p.Z) < SAME_POINT:
                    return v
                try:
                    editor.DeletePoint(v)
                except Exception:
                    return v
                break
        try:
            v = editor.AddPoint(p)
        except Exception as ex:
            log.line(u"  AddPoint {0} failed: {1}".format(log.pt(p), ex))
            v = None
        report['added' if v is not None else 'outside'] += 1
        if v is None:
            log.line(u"  point not added (outside the terrain?): {0}".format(log.pt(p)))
        return v

    for run in fill.fill_runs + fill.keep_runs:
        verts = [add(p) for p in run]
        for a, b in zip(verts, verts[1:]):
            if a is None or b is None:
                continue
            try:
                editor.AddSplitLine(a, b)
                report['creases'] += 1
            except Exception as ex:
                log.line(u"  crease {0} -> {1} failed: {2}".format(
                    log.pt(a.Position), log.pt(b.Position), ex))
    for p in fill.points:
        add(p)
    log.line(u"Result: {0}".format(report))
    return report
