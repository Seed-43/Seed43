# -*- coding: utf-8 -*-
"""What the existing tool engines do not make, for the New Rebar window:
pad starter bars and ties, column corner bars, extra beam layers, support
bars and anchorage, wall cross links, fabric and stiffeners, and the slab.

Each function runs inside the caller's open transaction on a host whose
frame the engine already read. Bars are single bars laid out as sets
(Revit's fixed number), through Snippets._wall_rebar helpers.
"""
import math

from pyrevit import DB
from Autodesk.Revit.DB.Structure import (Rebar, RebarStyle, RebarHookOrientation, RebarHostData,
                                         MultiplanarOption)

from Snippets import _wall_rebar as wr
from Snippets import _rebar_spec as sp

MM = 304.8
SLAB_TAG = u"Seed43 Slab Rebar"
Z = DB.XYZ.BasisZ


def _ft(mm):
    return mm / MM


def _tag(bar, tag):
    if tag:
        wr.tag_bar(bar, tag)
    return bar


def _poly(doc, host, bar_type, pts, normal, tag=None, closed=False, hook=None):
    """One bar through the points (a closed loop when `closed`), in the plane held by `normal`."""
    pts = list(pts)
    if closed:
        pts.append(pts[0])
    lines = [DB.Line.CreateBound(pts[i], pts[i + 1]) for i in range(len(pts) - 1)]
    L = RebarHookOrientation.Left
    style = RebarStyle.StirrupTie if (closed and hook is not None) else RebarStyle.Standard
    bar = Rebar.CreateFromCurves(doc, style, bar_type, hook, hook, host, normal, wr._curves(lines),
                                 L, L, True, True)
    return _tag(bar, tag)


def _set(bar, normal, direction, positions):
    """Lay the bar out over `positions` (distances along `direction`, first to last)."""
    if len(positions) > 1:
        wr.layout_set(bar, normal, direction, len(positions), abs(positions[-1] - positions[0]))


def _positions(length, o1, o2, sp_, mode_spacing=True, qty=None):
    return sp.pos(length, o1, o2, {"mode": u"Spacing", "sp": sp_})


# ── PAD: starters and ties ──────────────────────────────────────────────────

def pad_extras(doc, host, frame, st, bar_type, tie_type, mat_dm, tag):
    """Column starter bars (with their foot) and ties in the pad."""
    sb, g = st["Pad"]["sb"], st["Pad"]["geo"]
    col = st["Column"]
    D = frame.depth
    dm = float(sb["type"][1:])
    inset = col["geo"]["cs"] + float(col["ti"]["type"][1:]) + dm / 2.0
    xa, ya = g["cw"] / 2.0 - inset, g["cd"] / 2.0 - inset
    nx, ny = int(sb["nx"]), int(sb["ny"])
    xs = [-xa + 2 * xa * i / float(nx - 1) for i in range(nx)]
    ys = [-ya + 2 * ya * i / float(ny - 1) for i in range(ny)]
    ring = ([(x, -ya, 0.0, -1.0) for x in xs] + [(xa, y, 1.0, 0.0) for y in ys[1:]]
            + [(x, ya, 0.0, 1.0) for x in reversed(xs[:-1])] + [(-xa, y, -1.0, 0.0) for y in reversed(ys[1:-1])])
    cb = g["cb"]
    lap = col["ez"]["zl"] if (sb["linkLap"] and col["ez"]["where"] != u"None") else sb["lap"]
    z_top = D + float(lap)
    z_bend = cb + mat_dm + dm / 2.0
    made = 0
    for x, y, fx, fy in ring:
        if sb["foot"] == u"Full depth" or sb["foot"] == u"Straight":
            z0 = (cb + dm / 2.0) if sb["foot"] == u"Full depth" else D * 0.6
            pts = [frame.p(x, y, z_top), frame.p(x, y, z0)]
            normal = frame.ux if abs(fx) < 0.5 else frame.uy
        else:
            leg = float(sb["fl"])
            pts = [frame.p(x, y, z_top), frame.p(x, y, z_bend), frame.p(x - fx * leg, y - fy * leg, z_bend)]
            normal = Z.CrossProduct(frame.ux * (-fx if fx else 0.0) + frame.uy * (-fy if fy else 0.0))
        _poly(doc, host, bar_type, pts, normal, tag)
        made += 1
    if sb["ties"]:
        td = float(sb["ttype"][1:])
        tx, ty = g["cw"] / 2.0 - inset + dm / 2.0 + td / 2.0, g["cd"] / 2.0 - inset + dm / 2.0 + td / 2.0
        n = int(sb["tq"])
        top = D - 75.0
        gap = max((top - (z_bend + dm)) / float(n), 50.0)
        for k in range(n):
            z = top - k * gap
            loop = [frame.p(-tx, -ty, z), frame.p(tx, -ty, z), frame.p(tx, ty, z), frame.p(-tx, ty, z)]
            _poly(doc, host, tie_type, loop, Z, tag, closed=True)
            made += 1
    return made


# ── COLUMN: corner bars (the engine's main set is split) ────────────────────

def column_corners(engine, doc, corner_type, main_type):
    """Make the engine place the four corner bars with `corner_type`: its
    vertical set is called once for the corners and once for the rest."""
    orig = engine._vertical_set

    def patched(doc_, host, frame, bar_type, pts, angs, z0, z1, hook_type, hook_dir, hook_leg):
        if bar_type.Id != main_type.Id or len(pts) < 4:
            return orig(doc_, host, frame, bar_type, pts, angs, z0, z1, hook_type, hook_dir, hook_leg)
        mx = max(abs(p[0]) for p in pts)
        my = max(abs(p[1]) for p in pts)
        corner = [i for i, p in enumerate(pts) if abs(abs(p[0]) - mx) < 1e-6 and abs(abs(p[1]) - my) < 1e-6]
        rest = [i for i in range(len(pts)) if i not in corner]
        out = []
        for idx, bt in ((corner, corner_type), (rest, bar_type)):
            if idx:
                out += list(orig(doc_, host, frame, bt, [pts[i] for i in idx], [angs[i] for i in idx],
                                 z0, z1, hook_type, hook_dir, hook_leg))
        return out

    engine._vertical_set = patched
    return orig


# ── BEAM: layers, support bars, anchorage ───────────────────────────────────

def beam_patch(engine, doc, hook_type, hook_leg, mid_z):
    """Hook the ends of the bottom bars (anchorage) as the engine makes them."""
    orig = engine._straight_set

    def patched(doc_, host, bar_type, a, b, normal, n, span):
        bar = orig(doc_, host, bar_type, a, b, normal, n, span)
        if hook_type is not None and a.Z < (a.Z + 1e9) and getattr(patched, "bottom_z", None) is not None \
                and abs(a.Z - patched.bottom_z) < 0.01:
            mid = (a + b) * 0.5
            L, R = RebarHookOrientation.Left, RebarHookOrientation.Right
            bar.SetHookTypeId(0, hook_type.Id)
            bar.SetHookTypeId(1, hook_type.Id)
            for o0, o1 in ((L, L), (R, R), (L, R), (R, L)):
                bar.SetHookOrientation(0, o0)
                bar.SetHookOrientation(1, o1)
                doc_.Regenerate()
                if engine._hooks_toward(bar, mid, Z):
                    break
            if hook_leg > 0:
                bar.EnableHookLengthOverride(True)
                for ids in bar.GetOverridableHookParameters():
                    for pid in ids:
                        for p in bar.Parameters:
                            if p.Id == pid and not p.IsReadOnly:
                                p.Set(_ft(hook_leg))
        return bar

    engine._straight_set = patched
    return orig, patched


def beam_extras(doc, host, frame, st, bar_types, plan, tag=None):
    """Top bars at the supports beyond the mid span bars, and extra bottom layers."""
    from Snippets import _rebar_spec as spec
    g, tb, bb = st["Beam"]["geo"], st["Beam"]["tb"], st["Beam"]["bb"]
    made = 0
    top_dm = float(tb["type"][1:])
    bot_dm = float(bb["type"][1:])
    zt = plan["top"]["z"]
    half = max(abs(y) for y in plan["top"]["ys"]) if plan["top"]["ys"] else 0.0
    if tb["qs"] > tb["qm"]:
        mid = set(round(y, 3) for y in plan["top"]["ys"])
        allys = [-half + 2 * half * i / float(tb["qs"] - 1) for i in range(int(tb["qs"]))]
        extra = [y for y in allys if round(y, 3) not in mid]
        for y in extra:
            for x0, x1 in ((plan["x0"], plan["x0"] + tb["ex"]), (plan["L"] - plan["x0"] - tb["ex"], plan["L"] - plan["x0"])):
                _poly(doc, host, bar_types["top"], [frame.p(x0, y, zt), frame.p(x1, y, zt)], Z.CrossProduct(frame.ux), tag)
                made += 1
    ys = plan["bottom"]["ys"]
    for k in range(1, int(bb["layers"])):
        z = plan["bottom"]["z"] + k * (bot_dm + float(bb["gap"]))
        for y in ys:
            _poly(doc, host, bar_types["bottom"], [frame.p(plan["x0"], y, z), frame.p(plan["x1"], y, z)],
                  Z.CrossProduct(frame.ux), tag)
            made += 1
    return made


# ── WALL: cross links, fabric, stiffeners ───────────────────────────────────

FABRIC = {u"SL82": ((u"Ø8", 200.0), (u"Ø8", 200.0)), u"SL92": ((u"Ø10", 200.0), (u"Ø8", 200.0)),
          u"SL102": ((u"Ø10", 200.0), (u"Ø10", 200.0)), u"RL1218": ((u"Ø12", 100.0), (u"Ø8", 200.0))}


def _grid_z(frame, c, sv, h, ce):
    return sp.pos(h, ce, ce, {"mode": u"Spacing", "sp": sv})


def wall_extras(doc, host, frame, st, bar_for, tag, hook_for, grid=None):
    """Cross links, fabric (as loose bars of the nearest sizes) and stiffeners, kept inside the wall's
    outline. bar_for(type text) -> bar type."""
    g, xl, fa = st["Wall"]["geo"], st["Wall"]["xl"], st["Wall"]["fa"]
    L, T, H = frame.length, frame.thickness, frame.height
    ux, uy = frame.ux, frame.uy
    made = 0
    cf1, cf2, ce = g["cf1"], g["cf2"], g["ce"]
    try:
        poly = wr.outline(doc, host, frame)
    except Exception:
        poly = None
    if xl["on"]:
        ld = float(xl["type"][1:])
        hk = hook_for(xl["ha"])
        y0, y1 = -T / 2.0 + cf2 + ld / 2.0, T / 2.0 - cf1 - ld / 2.0
        zs = sp.pos(H, ce, ce, {"mode": u"Spacing", "sp": xl["sv"]})
        xs = sp.pos(L, ce, ce, {"mode": u"Spacing", "sp": xl["sh"]})
        # each end of the link wraps a horizontal bar: the bend is centred on the bar's axis, so the legs run
        # between the two horizontal bars' axes and lie one bend radius plus half the link's bar below (or above) them
        bt_ = bar_for(xl["type"])
        try:
            rb = bt_.StirrupTieBendDiameter * MM / 2.0
        except Exception:
            rb = 2.0 * ld
        link_off = (grid or {}).get("dh", 0.0) / 2.0 + ld / 2.0      # the straight leg touches the horizontal bar
        if grid and grid.get("yh"):
            # Revit puts the straight leg's ends a bend's outer radius inside the line it is given, so the line runs
            # that much past the horizontal bars' axes and the bends come out centred on the bars
            ye = grid["yh"] + rb + ld
            y0, y1 = -ye, ye
        if grid:                                         # sit on the mesh crossings, not on a grid of their own
            gz, gx = grid["zs"], [x + L / 2.0 for x in grid["xs"]]
            zs = sorted(set(min(gz, key=lambda q: abs(q - z)) for z in zs))
            xs = sorted(set(min(gx, key=lambda q: abs(q - x)) for x in xs))
        try:
            opens, hpolys = wr.openings(doc, host, frame), wr.hole_polys(doc, host, frame)
        except Exception:
            opens, hpolys = [], {}

        def in_opening(x, z):                            # x from the wall's centre; doors, windows, cutouts
            for b_ in opens:
                if b_[0] - ce <= x <= b_[1] + ce and b_[2] - ce <= z <= b_[3] + ce:
                    hp = hpolys.get(tuple(round(v, 1) for v in b_))
                    if not hp or any(a - ce <= x <= c + ce for a, c in wr.spans(hp, z, u"z", b_[0], b_[1])):
                        return True
            return False
        for z0 in zs:
            # the leg lies against the horizontal bar (below it in the lower half, above it in the upper), the
            # hooks turn up (Left) in the lower half and down (Right) in the upper half, so they stay in the wall
            up = z0 > H / 2.0
            z = z0 + (1.0 if up else -1.0) * link_off
            L_ = RebarHookOrientation.Right if up else RebarHookOrientation.Left
            inside = [x for x in xs if not in_opening(x - L / 2.0, z0)
                      and any(a + ce <= x - L / 2.0 <= b - ce for a, b in wr.spans(poly, z0, u"z", -L / 2.0, L / 2.0))]
            groups, cur = [], []
            for x in xs:
                if x in inside:
                    cur.append(x)
                elif cur:
                    groups.append(cur)
                    cur = []
            if cur:
                groups.append(cur)
            for grp in groups:
                bar = Rebar.CreateFromCurves(doc, RebarStyle.StirrupTie, bar_for(xl["type"]), hk, hk, host, ux,
                                             wr._curves([DB.Line.CreateBound(frame.p(grp[0] - L / 2.0, y0, z),
                                                                             frame.p(grp[0] - L / 2.0, y1, z))]),
                                             L_, L_, True, True)
                _tag(bar, tag)
                _set(bar, ux, ux, grp)
                made += len(grp)
    if fa["on"]:
        (vt, vs), (ht, hs) = FABRIC[fa["mesh"]]
        layers = [cf1] if fa["lay"] == u"One face" else [cf1, cf2]
        for i, c in enumerate(layers):
            side = 1.0 if i == 0 else -1.0
            yv = side * (T / 2.0 - c - 20.0)
            yh = side * (T / 2.0 - c - 20.0 - float(vt[1:]))
            for typ, spc, vertical, y in ((vt, vs, True, yv), (ht, hs, False, yh)):
                bt = bar_for(typ)
                if vertical:
                    xs = sp.pos(L, ce, ce, {"mode": u"Spacing", "sp": spc})
                    if not poly:
                        bar = wr.bar(doc, host, bt, [frame.p(xs[0] - L / 2.0, y, ce), frame.p(xs[0] - L / 2.0, y, H - ce)], ux)
                        _set(bar, ux, ux, xs)
                        _tag(bar, tag)
                        made += len(xs)
                    else:
                        for x in xs:
                            for za, zb in wr.spans(poly, x - L / 2.0, u"x", 0.0, H):
                                lo, hi = max(ce, za + ce), min(H - ce, zb - ce)
                                if hi - lo >= 60.0:
                                    _tag(wr.bar(doc, host, bt, [frame.p(x - L / 2.0, y, lo), frame.p(x - L / 2.0, y, hi)], ux), tag)
                                    made += 1
                else:
                    zs = sp.pos(H, ce, ce, {"mode": u"Spacing", "sp": spc})
                    if not poly:
                        bar = wr.bar(doc, host, bt, [frame.p(ce - L / 2.0, y, zs[0]), frame.p(L / 2.0 - ce, y, zs[0])], Z)
                        _set(bar, Z, Z, zs)
                        _tag(bar, tag)
                        made += len(zs)
                    else:
                        for z in zs:
                            for xa, xb in wr.spans(poly, z, u"z", -L / 2.0, L / 2.0):
                                lo, hi = max(-L / 2.0 + ce, xa + ce), min(L / 2.0 - ce, xb - ce)
                                if hi - lo >= 60.0:
                                    _tag(wr.bar(doc, host, bt, [frame.p(lo, y, z), frame.p(hi, y, z)], Z), tag)
                                    made += 1
    for key in ("ls", "rs", "is"):
        v = st["Wall"][key]
        if not v["on"]:
            continue
        if key == "ls":
            x = -L / 2.0 + ce + v["o1"]
        elif key == "rs":
            x = L / 2.0 - ce - v["o2"]
        else:
            x = 0.0
        faces = [g["cf1"]] if v.get("face", u"Both faces") == u"One face" else [g["cf1"], g["cf2"]]
        dm = float(v["type"][1:])
        for za, zb in wr.spans(poly, x, u"x", 0.0, H):
            lo, hi = max(ce + v["o1"], za + ce), min(H - ce - v["o2"], zb - ce)
            if hi - lo < 60.0:
                continue
            for i, c in enumerate(faces):
                y = (1.0 if i == 0 else -1.0) * (T / 2.0 - c - dm / 2.0 - 20.0)
                bar = wr.bar(doc, host, bar_for(v["type"]), [frame.p(x, y, lo), frame.p(x, y, hi)], ux)
                _tag(bar, tag)
                made += 1
    return made


# ── SLAB ────────────────────────────────────────────────────────────────────

class SlabFrame(object):
    """A level slab's box in plan (model axes): origin at the lowest corner, underside."""

    def __init__(self, origin, A, B, t):
        self.origin, self.A, self.B, self.t = origin, A, B, t

    def p(self, x, y, z):
        return DB.XYZ(self.origin.X + _ft(x), self.origin.Y + _ft(y), self.origin.Z + _ft(z))


def read_slab(doc, floor):
    if not isinstance(floor, DB.Floor):
        raise ValueError(u"Pick a slab (a floor).")
    data = RebarHostData.GetRebarHostData(floor)
    if data is None or not data.IsValidHost():
        raise ValueError(u"That slab cannot host rebar (is its structural material concrete?).")
    pts = []
    for s in wr._solids(floor):
        for e in s.Edges:
            for p in e.Tessellate():
                pts.append(p)
    if not pts:
        raise ValueError(u"That slab has no solid geometry to read its size from.")
    xs, ys, zs = [p.X for p in pts], [p.Y for p in pts], [p.Z for p in pts]
    return SlabFrame(DB.XYZ(min(xs), min(ys), min(zs)), (max(xs) - min(xs)) * MM, (max(ys) - min(ys)) * MM,
                     (max(zs) - min(zs)) * MM)


def _top_face(floor):
    from Autodesk.Revit.DB import HostObjectUtils
    best = None
    for ref in HostObjectUtils.GetTopFaces(floor):
        f = floor.GetGeometryObjectFromReference(ref)
        if isinstance(f, DB.PlanarFace) and (best is None or f.Area > best.Area):
            best = f
    return best


def slab_outline(floor, frame):
    """The slab's outer outline as a polygon of (x, y) mm from the frame's lowest corner,
    or None when it is a plain rectangle."""
    best = _top_face(floor)
    if best is None:
        return None
    o = frame.origin
    loops = wr._face_loops(best, lambda q: ((q.X - o.X) * MM, (q.Y - o.Y) * MM))
    if not loops:
        return None

    def area(lp):
        return abs(sum(lp[k][0] * lp[(k + 1) % len(lp)][1] - lp[(k + 1) % len(lp)][0] * lp[k][1] for k in range(len(lp)))) / 2.0
    poly = max(loops, key=area)
    if area(poly) >= 0.995 * frame.A * frame.B:
        return None
    return poly


def _slab_holes(floor, frame):
    """Holes in the slab's top face as [((x, y, w, h), polygon or None)] in mm from the frame's
    lowest corner (model axes). Edges of the outline are not holes."""
    best = _top_face(floor)
    if best is None:
        return []
    o = frame.origin

    def to_xy(q):
        return ((q.X - o.X) * MM, (q.Y - o.Y) * MM)
    loops = wr._face_loops(best, to_xy)
    out = []
    for b in wr.empty_boxes(loops, 0.0, frame.A, 0.0, frame.B, max(5.0, min(frame.A, frame.B) / 250.0)):
        if b["touch"]:
            continue
        out.append(((b["x0"], b["y0"], b["x1"] - b["x0"], b["y1"] - b["y0"]), b.get("loop")))
    return out


def slab_cutouts(floor, frame):
    """Holes in the slab's top face as [(x, y, w, h)] in mm from the frame's lowest corner."""
    return sorted(b for b, _lp in _slab_holes(floor, frame))


def slab_hole_polys(floor, frame):
    """{(x, y, w, h): polygon} for the holes that are not boxes."""
    return dict((b, lp) for b, lp in _slab_holes(floor, frame) if lp)


def _poly_fits(poly, o):
    """A stored hole polygon still matches the row's box (the row was not edited)."""
    xs, ys = [p[0] for p in poly], [p[1] for p in poly]
    return (abs(min(xs) - o["x"]) < 2 and abs(min(ys) - o["y"]) < 2 and abs(max(xs) - o["x"] - o["w"]) < 2
            and abs(max(ys) - o["y"] - o["h"]) < 2)


def _free(lo, hi, blocks):
    """The pieces of [lo, hi] left after removing the blocks (lo, hi)."""
    out, cur = [], lo
    for a, b in sorted(blocks):
        if b <= cur or a >= hi:
            continue
        if a - cur >= wr.MIN_PIECE:
            out.append((cur, a))
        cur = max(cur, b)
    if hi - cur >= wr.MIN_PIECE:
        out.append((cur, hi))
    return out


def _mesh(doc, host, frame, bar_type, sx, sy, z_x, z_y, cs, ce, openings, cut, tag, poly=None):
    """A two-way mesh: bars along x at spacing sy, and along y at spacing sx, each run of
    positions with the same free pieces made as one laid-out set."""
    made = 0
    A, B = frame.A, frame.B
    for along_x in (True, False):
        length, across = (A, B) if along_x else (B, A)
        spc = sy if along_x else sx
        z = z_x if along_x else z_y
        locs = sp.pos(across, cs, cs, {"mode": u"Spacing", "sp": spc})
        items = []
        for c in locs:
            blocks = []
            if cut:
                for o in openings:
                    ox, oy, ow, oh = o["x"], o["y"], o["w"], o["h"]
                    a0, a1, b0, b1 = (ox, ox + ow, oy, oy + oh) if along_x else (oy, oy + oh, ox, ox + ow)
                    if b0 <= c <= b1:
                        hp = o.get("poly")
                        if hp and _poly_fits(hp, o):
                            blocks.extend((a - 0.0, b) for a, b in wr.spans(hp, c, u"z" if along_x else u"x", a0, a1))
                        else:
                            blocks.append((a0, a1))
            pieces = []
            for a, b in wr.spans(poly, c, u"z" if along_x else u"x", 0.0, length):
                pieces.extend(_free(max(ce, a + ce), min(length - ce, b - ce), blocks))
            items.append((c, tuple(pieces)))
        for first, last, n, segs in wr.runs(items):
            for a, b in segs:
                if along_x:
                    bar = wr.bar(doc, host, bar_type, [frame.p(a, first, z), frame.p(b, first, z)], Z.CrossProduct(DB.XYZ.BasisX))
                    _set(bar, Z.CrossProduct(DB.XYZ.BasisX), DB.XYZ.BasisY, [first, last] if n > 1 else [first])
                else:
                    bar = wr.bar(doc, host, bar_type, [frame.p(first, a, z), frame.p(first, b, z)], Z.CrossProduct(DB.XYZ.BasisY))
                    _set(bar, Z.CrossProduct(DB.XYZ.BasisY), DB.XYZ.BasisX, [first, last] if n > 1 else [first])
                _tag(bar, tag)
                made += n
    return made


def _bar_inside(poly, frame, pts):
    """Both ends of a straight bar (model points) lie inside the slab outline."""
    o = frame.origin
    return all(wr.inside(poly, (p.X - o.X) * MM, (p.Y - o.Y) * MM) for p in pts)


def reinforce_slab(doc, host, frame, st, bar_for, tag=SLAB_TAG):
    """Make the bars of the Slab settings on one slab. Returns the number of bars."""
    sg = st["Slab"]
    g, bm, tm, eb, su, ob, op = sg["geo"], sg["bm"], sg["tm"], sg["eb"], sg["su"], sg["ob"], sg["op"]
    openings = op["rows"]
    made = 0
    try:
        poly = slab_outline(host, frame)
    except Exception:
        poly = None
    cb, ct, ce = g["cb"], g["ct"], g["ce"]
    bd = float(bm["type"][1:])
    made += _mesh(doc, host, frame, bar_for(bm["type"]), bm["sx"], bm["sy"], cb + bd / 2.0, cb + bd * 1.5,
                  ce, ce, openings, ob["cut"], tag, poly)
    td = None
    if tm["on"]:
        td = float(tm["type"][1:])
        t = frame.t
        made += _mesh(doc, host, frame, bar_for(tm["type"]), tm["sx"], tm["sy"], t - ct - td * 1.5, t - ct - td / 2.0,
                      ce, ce, openings, ob["cut"], tag, poly)
    ztop = frame.t - ct - (td or 10.0) * 2.5
    if eb["on"]:
        d = float(eb["type"][1:])
        bt = bar_for(eb["type"])
        for along_x in (True, False):
            length, across = (frame.A, frame.B) if along_x else (frame.B, frame.A)
            locs = sp.pos(length, ce, ce, {"mode": u"Spacing", "sp": eb["sp"]})
            for edge in (ce, across - ce):
                e0, e1 = (edge, edge + eb["len"]) if edge < across / 2.0 else (edge - eb["len"], edge)
                for c in locs:
                    pts = ([frame.p(c, e0, ztop), frame.p(c, e1, ztop)] if along_x
                           else [frame.p(e0, c, ztop), frame.p(e1, c, ztop)])
                    if poly and not _bar_inside(poly, frame, pts):
                        continue
                    _tag(wr.bar(doc, host, bt, pts, Z.CrossProduct(pts[1] - pts[0])), tag)
                    made += 1
    if su["on"]:
        bt = bar_for(su["type"])
        for along_x in (True, False):
            length, across = (frame.A, frame.B) if along_x else (frame.B, frame.A)
            locs = sp.pos(length, ce, ce, {"mode": u"Spacing", "sp": su["sp"]})
            for edge in (ce, across - ce):
                e0, e1 = (edge, edge + su["ex"]) if edge < across / 2.0 else (edge - su["ex"], edge)
                for c in locs:
                    pts = ([frame.p(c, e0, ztop - 12.0), frame.p(c, e1, ztop - 12.0)] if along_x
                           else [frame.p(e0, c, ztop - 12.0), frame.p(e1, c, ztop - 12.0)])
                    if poly and not _bar_inside(poly, frame, pts):
                        continue
                    _tag(wr.bar(doc, host, bt, pts, Z.CrossProduct(pts[1] - pts[0])), tag)
                    made += 1
    if ob["on"]:
        bt = bar_for(ob["type"])
        nx, ny = Z.CrossProduct(DB.XYZ.BasisX), Z.CrossProduct(DB.XYZ.BasisY)
        holes = [o["poly"] for o in openings if o.get("poly") and _poly_fits(o["poly"], o)]

        def clear(a, b):
            """The bar a-b (model points) stays out of every shaped hole and inside the outline."""
            for k in range(0, 9):
                q = a + (b - a) * (k / 8.0)
                x, y = (q.X - frame.origin.X) * MM, (q.Y - frame.origin.Y) * MM
                if any(wr.inside(h, x, y) for h in holes) or (poly and not wr.inside(poly, x, y)):
                    return False
            return True
        for o in openings:
            x0, y0, x1, y1 = o["x"], o["y"], o["x"] + o["w"], o["y"] + o["h"]
            ex, zz = ob["ex"], ztop - 24.0
            for k in range(int(ob["tq"])):
                off = 40.0 + k * 40.0
                for yy in (y0 - off, y1 + off):
                    a_, b_ = frame.p(x0 - ex, yy, zz), frame.p(x1 + ex, yy, zz)
                    if clear(a_, b_):
                        _tag(wr.bar(doc, host, bt, [a_, b_], nx), tag)
                        made += 1
                for xx in (x0 - off, x1 + off):
                    a_, b_ = frame.p(xx, y0 - ex, zz), frame.p(xx, y1 + ex, zz)
                    if clear(a_, b_):
                        _tag(wr.bar(doc, host, bt, [a_, b_], ny), tag)
                        made += 1
            for cx, cy, dx, dy in ((x0, y0, 1, 1), (x1, y0, -1, 1), (x0, y1, 1, -1), (x1, y1, -1, -1)):
                for k in range(int(ob["cq"])):
                    r = 250.0 + k * 40.0
                    a = frame.p(cx - dx * r, cy - dy * r, zz - 12.0)
                    b_ = frame.p(cx + dx * r, cy + dy * r, zz - 12.0)
                    if clear(a, b_):
                        _tag(wr.bar(doc, host, bt, [a, b_], Z.CrossProduct(b_ - a)), tag)
                        made += 1
    return made


# ── DROSSBACH DUCTS (PC wall) ───────────────────────────────────────────────

DUCT_TAG = u"Seed43 Drossbach duct"
_GENERIC_MODELS = DB.BuiltInCategory.OST_GenericModel


def remove_ducts(doc, host):
    """Delete duct formers made before they carried a key (tagged in Comments only) inside a wall's box.
    Keyed ducts are updated in place by wall_ducts. Needs an open transaction."""
    import s43_key
    bb = host.get_BoundingBox(None)
    if bb is None:
        return 0
    gone = []
    found = list(DB.FilteredElementCollector(doc).OfClass(DB.DirectShape))
    found += list(DB.FilteredElementCollector(doc).OfCategory(DB.BuiltInCategory.OST_StructuralColumns)
                  .WhereElementIsNotElementType())
    for ds in found:
        p = ds.get_Parameter(DB.BuiltInParameter.ALL_MODEL_INSTANCE_COMMENTS)
        if p is None or p.AsString() != DUCT_TAG or s43_key.get(ds):
            continue
        b = ds.get_BoundingBox(None)
        if b is None:
            continue
        c = (b.Min + b.Max) * 0.5
        if bb.Min.X - 0.01 <= c.X <= bb.Max.X + 0.01 and bb.Min.Y - 0.01 <= c.Y <= bb.Max.Y + 0.01 and bb.Min.Z - 0.01 <= c.Z <= bb.Max.Z + 0.01:
            gone.append(ds.Id)
    for i in gone:
        doc.Delete(i)
    return len(gone)


def _keyed_ducts(doc, host):
    """{key: instance} of the duct columns this tool made on the wall."""
    import s43_key
    prefix = s43_key.make_key(host, u"dd", u"")
    bb = host.get_BoundingBox(None)
    out = {}
    for el in DB.FilteredElementCollector(doc).OfCategory(DB.BuiltInCategory.OST_StructuralColumns).WhereElementIsNotElementType():
        k = s43_key.get(el)
        parts = k.split(u"|")
        if len(parts) != 3 or parts[1] != u"dd" or bb is None:
            continue
        # a duct belongs to the wall it stands in: a copy of a wall carries the old wall's key, so a key that
        # names this wall but sits in another one is left alone, and a foreign key inside this wall is taken over
        b = el.get_BoundingBox(None)
        if b is None:
            continue
        c = (b.Min + b.Max) * 0.5
        if not (bb.Min.X - 0.01 <= c.X <= bb.Max.X + 0.01 and bb.Min.Y - 0.01 <= c.Y <= bb.Max.Y + 0.01
                and bb.Min.Z - 0.01 <= c.Z <= bb.Max.Z + 0.01):
            continue
        nk = prefix + parts[2]
        if nk in out:
            continue
        if k == nk or s43_key.set_key(el, nk):
            out[nk] = el
    return out


def wall_ducts(doc, host, frame, st):
    """Drossbach duct formers: instances of the loadable 'Drossbach Duct - Column' family (see duct_family),
    standing in the wall at its bottom and/or top edge. The family must be loaded first (duct_family.ensure_family,
    outside a transaction). Needs an open transaction. Returns how many were made."""
    import duct_family as df
    from Autodesk.Revit.DB.Structure import StructuralType
    import math
    import s43_key
    dd = st["Wall"]["dd"]
    old = _keyed_ducts(doc, host)
    if not dd["on"]:
        for el in old.values():
            doc.Delete(el.Id)
        return 0
    g = st["Wall"]["geo"]
    L, T, H = frame.length, frame.thickness, frame.height
    out = sp.duct_outside(dd)
    r = out / 2.0
    try:
        poly = wr.outline(doc, host, frame)
    except Exception:
        poly = None
    opens = wr.openings(doc, host, frame)
    zs = []
    if dd["where"] in (u"Bottom edge", u"Both edges"):
        zs.append((0.0, float(dd["len"])))
    if dd["where"] in (u"Top edge", u"Both edges"):
        zs.append((H - float(dd["len"]), H))
    y = {u"Centre": 0.0, u"Face 1": T / 2.0 - g["cf1"] - r - 5.0, u"Face 2": -(T / 2.0 - g["cf2"] - r - 5.0)}[dd["face"]]
    symbol = None
    for fam in DB.FilteredElementCollector(doc).OfClass(DB.Family):
        if fam.Name == df.COLUMN:
            for i in fam.GetFamilySymbolIds():
                s = doc.GetElement(i)
                if DB.Element.Name.GetValue(s) == df.type_name(int(dd["size"])):
                    symbol = s
    if symbol is None:
        raise ValueError(u"The Drossbach duct family has no type for size %s." % dd["size"])
    if not symbol.IsActive:
        symbol.Activate()
        doc.Regenerate()
    levels = sorted(DB.FilteredElementCollector(doc).OfClass(DB.Level), key=lambda lv: lv.Elevation)
    made = 0
    for n, xr in enumerate(sp.pos(L, dd["off"], dd["off"], {"mode": u"Spacing", "sp": dd["sp"]})):
        x = xr - L / 2.0
        for m, (z0, z1) in enumerate(zs):
            if dd["skip"] and any(a - r < x < b + r and c < z1 and d > z0 for a, b, c, d in opens):
                continue
            if poly and not any(a <= z0 + 1.0 and b >= z1 - 1.0 for a, b in wr.spans(poly, x, u"x", 0.0, H)):
                continue
            base, top = frame.p(x, y, z0), frame.p(x, y, z1)
            level = ([lv for lv in levels if lv.Elevation <= base.Z + 0.001][-1:] or levels[:1])[0]
            key = s43_key.make_key(host, u"dd", u"%d.%d" % (n, m))
            inst = old.pop(key, None)
            if inst is None:
                inst = doc.Create.NewFamilyInstance(base, symbol, level, StructuralType.Column)
            else:                                                  # same duct, so move and retype it in place
                if inst.GetTypeId() != symbol.Id:
                    inst.ChangeTypeId(symbol.Id)
                here = inst.Location.Point
                shift = DB.XYZ(base.X - here.X, base.Y - here.Y, 0.0)
                if shift.GetLength() > 1e-6:
                    DB.ElementTransformUtils.MoveElement(doc, inst.Id, shift)
            for bip, v in ((DB.BuiltInParameter.FAMILY_BASE_LEVEL_PARAM, level.Id),
                           (DB.BuiltInParameter.FAMILY_TOP_LEVEL_PARAM, level.Id),
                           (DB.BuiltInParameter.FAMILY_BASE_LEVEL_OFFSET_PARAM, base.Z - level.Elevation),
                           (DB.BuiltInParameter.FAMILY_TOP_LEVEL_OFFSET_PARAM, top.Z - level.Elevation)):
                inst.get_Parameter(bip).Set(v)
            s43_key.set_key(inst, key)                             # the hidden key only: Comments stays free
            made += 1
    for el in old.values():                                        # ducts no longer wanted
        doc.Delete(el.Id)
    return made


# ── NIB / IN-SITU WALL ──────────────────────────────────────────────────────

NIB_TAG = u"Seed43 Nib Wall Rebar"


def reinforce_nib(doc, host, frame, st, bar_for, tag=NIB_TAG):
    """Vertical bars with a foot into the base, horizontal bars, top bars and
    U-bars at free ends, on a straight in-situ wall (frame from read_wall)."""
    import copy
    st2 = copy.deepcopy(st)
    st2["Nib"]["geo"]["Hw"] = frame.height          # the table is read at the wall's own height
    sg = sp.nib_effective(st2)["Nib"]
    g, vb, hb, tp, fe = sg["geo"], sg["vb"], sg["hb"], sg["tp"], sg["fe"]
    L, T, H = frame.length, frame.thickness, frame.height
    ux = frame.ux
    ce = g["ce"]
    made = 0
    dv, dh = float(vb["type"][1:]), float(hb["type"][1:])
    inner = lambda c, d: T / 2.0 - c - d / 2.0
    if vb["face"] == u"Both faces":
        vys = [inner(g["cf1"], dv), -inner(g["cf2"], dv)]
    elif vb["face"] == u"One face":
        vys = [inner(g["cf1"], dv)]
    else:
        vys = [0.0]
    xs = sp.pos(L, ce, ce, {"mode": u"Spacing", "sp": vb["sp"]})
    zb = -float(vb["embed"]) if vb["foot"] != u"Full depth" else -float(vb["embed"])
    if vb["shape"] == u"Link":
        # a closed link round the nib's section, laid out along the wall
        y0, y1 = -T / 2.0 + g["cf2"] + dv / 2.0, T / 2.0 - g["cf1"] - dv / 2.0
        zlo = zb if vb["foot"] != u"Straight" else zb
        x = xs[0] - L / 2.0
        loop = [frame.p(x, y0, H - ce), frame.p(x, y0, zlo), frame.p(x, y1, zlo), frame.p(x, y1, H - ce)]
        bar = wr.bar(doc, host, bar_for(vb["type"]), loop + [loop[0]], ux)
        _tag(bar, tag)
        _set(bar, ux, ux, xs)
        made += len(xs)
        vys = []
    for y in vys:
        top = frame.p(xs[0] - L / 2.0, y, H - ce)
        bot = frame.p(xs[0] - L / 2.0, y, zb)
        pts = [top, bot]
        if vb["foot"] == u"90° bend" and vb["fl"] > 0:
            leg = -vb["fl"] if y > 0 else vb["fl"]
            pts.append(frame.p(xs[0] - L / 2.0, y + leg, zb))
        bar = wr.bar(doc, host, bar_for(vb["type"]), pts, ux)
        _tag(bar, tag)
        _set(bar, ux, ux, xs)
        made += len(xs)
    if hb["rows"] > 0:
        zs = [H * (i + 0.5) / hb["rows"] for i in range(int(hb["rows"]))]
    else:
        zs = sp.pos(H, ce, ce, {"mode": u"Spacing", "sp": hb["sp"]})
    if hb["face"] == u"Both faces":
        hys = [inner(g["cf1"], dh) - dv, -(inner(g["cf2"], dh) - dv)]
    elif hb["face"] == u"Centre":
        hys = [0.0]
    else:
        hys = [inner(g["cf1"], dh) - dv]
    for y in hys:
        bar = wr.bar(doc, host, bar_for(hb["type"]),
                     [frame.p(ce - L / 2.0, y, zs[0]), frame.p(L / 2.0 - ce, y, zs[0])], Z)
        _tag(bar, tag)
        _set(bar, Z, Z, zs)
        made += len(zs)
    if tp["on"]:
        td = float(tp["type"][1:])
        q = int(tp["qty"])
        span = T - g["cf1"] - g["cf2"] - td
        for k in range(q):
            y = -span / 2.0 + (0.0 if q == 1 else span * k / float(q - 1))
            bar = wr.bar(doc, host, bar_for(tp["type"]),
                         [frame.p(ce - L / 2.0, y, H - ce - td / 2.0), frame.p(L / 2.0 - ce, y, H - ce - td / 2.0)], Z)
            _tag(bar, tag)
            made += 1
    if fe["on"]:
        joins = wr.joins(doc, host, frame)
        fd = float(fe["type"][1:])
        y1, y2 = inner(g["cf1"], fd), -inner(g["cf2"], fd)
        fzs = sp.pos(H, ce, ce, {"mode": u"Spacing", "sp": fe["sp"]})
        for end, sign in ((0, -1.0), (1, 1.0)):
            if joins.get(end):
                continue
            xe = sign * (L / 2.0 - ce)
            xl = xe - sign * float(fe["leg"])
            bar = wr.bar(doc, host, bar_for(fe["type"]),
                         [frame.p(xl, y1, fzs[0]), frame.p(xe, y1, fzs[0]), frame.p(xe, y2, fzs[0]), frame.p(xl, y2, fzs[0])], Z)
            _tag(bar, tag)
            _set(bar, Z, Z, fzs)
            made += len(fzs)
    return made
