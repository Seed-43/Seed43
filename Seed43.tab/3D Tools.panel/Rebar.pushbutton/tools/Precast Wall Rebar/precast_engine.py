# -*- coding: utf-8 -*-
"""Precast wall reinforcing: native Revit rebar hosted on a straight
precast (or other concrete) wall panel.

Everything is set out in the panel's own frame, in mm (see Snippets._wall_rebar):
x along the panel from its centre, y across it, z up from its base.

layout() is pure arithmetic (no Revit): the window draws from it and
reinforce() builds from it, so the drawing and the model cannot disagree.

A panel gets, each switched on or off:
  - mesh: horizontal and vertical bars, one layer in the centre or a layer
    at each face, stopped short of each opening by the cover;
  - trim bars round each opening, with a diagonal across each corner;
  - a bar along the panel's edges;
  - starter bars projecting from the bottom edge;
  - loop ligatures projecting from the side edges;
  - crossed stiffener bars round each lifting insert in the top edge.

Bars made here carry BAR_TAG in their Comments, so an update replaces only
the bars this tool made and leaves hand-drawn bars alone.
"""
import math

from Autodesk.Revit import DB
from Snippets import _wall_rebar as wr

__all__ = ["LAYOUTS", "layout_names", "layout_info", "numbers", "layout", "bar_length",
           "reinforce", "remove_bars", "tagged_bars", "read_wall", "BAR_TAG", "MM"]

# ── CONSTANTS ───────────────────────────────────────────────────────────────

MM = wr.MM
BAR_TAG = u"Seed43 Precast Wall Rebar"
EDGE = 150.0                # mm: the first starter or ligature sits this far from the panel's end

# --- Layouts ---
# (key, name in the list, defaults).
_COMMON = {"face_cover": u"30", "edge_cover": u"25", "m_on": True, "m_outer": u"v",
           "t_on": True, "t_bar": u"HD12", "t_gap": u"50", "t_ext": u"400", "t_diag": True,
           "t_dlen": u"600", "e_on": True, "e_bar": u"HD12", "e_where": u"top",
           "s_on": True, "s_bar": u"HD16", "s_sp": u"600", "s_proj": u"300", "s_embed": u"700",
           "g_on": True, "g_bar": u"HD10", "g_sides": u"both", "g_sp": u"300", "g_proj": u"150",
           "g_embed": u"300", "k_on": False, "k_n": u"2", "k_top": u"400", "k_side": u"500",
           "k_bar": u"HD12", "k_len": u"800"}


def _layout(extra):
    d = dict(_COMMON)
    d.update(extra)
    return d


LAYOUTS = [
    (u"precast_150", u"150 panel - one mesh layer in the centre, HD10 at 200",
     _layout({"wall_t": u"150", "m_place": u"centre", "mh_bar": u"HD10", "mh_sp": u"200",
              "mv_bar": u"HD10", "mv_sp": u"200"})),
    (u"precast_200", u"200 panel - a mesh layer at each face, HD12 at 200",
     _layout({"wall_t": u"200", "m_place": u"faces", "mh_bar": u"HD12", "mh_sp": u"200",
              "mv_bar": u"HD12", "mv_sp": u"200"})),
    (u"precast_250", u"250 panel - a mesh layer at each face, HD12 at 150",
     _layout({"wall_t": u"250", "m_place": u"faces", "mh_bar": u"HD12", "mh_sp": u"150",
              "mv_bar": u"HD12", "mv_sp": u"150", "s_bar": u"HD20", "s_sp": u"500"})),
]


# ── HELPERS (private to this file) ──────────────────────────────────────────

def _spread(a, b, n):
    if n <= 1:
        return [(a + b) / 2.0]
    return [a + (b - a) * i / float(n - 1) for i in range(n)]


def _positions(lo, hi, spacing):
    """Bar positions from lo to hi: Revit's maximum spacing (the fewest gaps
    that keep every gap within the spacing), evenly spread."""
    if hi - lo <= 1e-6:
        return [(lo + hi) / 2.0]
    gaps = int(math.ceil((hi - lo) / spacing - 1e-6))
    return _spread(lo, hi, gaps + 1)


def _centre_positions(lo, hi, spacing):
    """Positions from lo to hi worked from the middle outward: a bar on the centre line and the same number each
    way, evenly spaced (never wider than `spacing`), the last ones on lo and hi."""
    if hi - lo <= 1e-6:
        return [(lo + hi) / 2.0]
    mid, half = (lo + hi) / 2.0, (hi - lo) / 2.0
    m = int(math.ceil(half / max(25.0, spacing) - 1e-6))
    return [mid + k * half / m for k in range(-m, m + 1)]


def _spans(poly, pos, axis, lo, hi):
    """Where a line across the wall's outline (a polygon of (x, z) points, None for a
    rectangle) is inside it: [(a, b)]. axis "x": the vertical line at x=pos gives z spans;
    axis "z": the horizontal line at z=pos gives x spans."""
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


def _top(poly, x, H):
    sp = _spans(poly, x, u"x", 0.0, H)
    return sp[-1][1] if sp else 0.0


def _envelope(poly, x0, x1, H):
    """The top edge of the outline between x0 and x1 as [(x, z)] corner points."""
    xs = sorted(set([x0, x1] + [q[0] for q in poly if x0 < q[0] < x1]))
    return [(x, _top(poly, x, H)) for x in xs]


def _free(lo, hi, blocks):
    """The parts of lo..hi not covered by `blocks` [(a, b)], none under MIN_PIECE."""
    out = []
    cursor = lo
    for a, b in sorted(blocks):
        if a > cursor:
            out.append((cursor, min(a, hi)))
        cursor = max(cursor, b)
    if cursor < hi:
        out.append((cursor, hi))
    return [(a, b) for a, b in out if b - a >= wr.MIN_PIECE]


def _layers(o):
    """The mesh layers: [{dir, y, dm, side}], from the front face (+y) in."""
    T, fc = o["T"], o["face_cover"]
    dirs = (u"h", u"v") if o["m_outer"] == u"h" else (u"v", u"h")
    dm = {u"h": o["mh_dm"], u"v": o["mv_dm"]}
    d1, d2 = dm[dirs[0]], dm[dirs[1]]
    out = []
    if o["m_place"] == u"centre":
        out.append({"dir": dirs[0], "y": -d2 / 2.0, "dm": d1, "side": u"c"})
        out.append({"dir": dirs[1], "y": d1 / 2.0, "dm": d2, "side": u"c"})
    elif o.get("m_gap") is not None:
        # worked from the centre outward: the inner layer against half the centre gap, the outer layer on it;
        # the face cover is whatever is left (the window flags it when it is under the minimum)
        gap = o["m_gap"]
        for sign, side in ((1, u"f"), (-1, u"b")):
            if side == u"b" and o["m_place"] != u"faces":
                continue
            out.append({"dir": dirs[0], "y": sign * (gap / 2.0 + d2 + d1 / 2.0), "dm": d1, "side": side})
            out.append({"dir": dirs[1], "y": sign * (gap / 2.0 + d2 / 2.0), "dm": d2, "side": side})
    else:
        for sign, side in ((1, u"f"), (-1, u"b")):
            if side == u"b" and o["m_place"] != u"faces":
                continue
            out.append({"dir": dirs[0], "y": sign * (T / 2.0 - fc - d1 / 2.0), "dm": d1, "side": side})
            out.append({"dir": dirs[1], "y": sign * (T / 2.0 - fc - d1 - d2 / 2.0), "dm": d2, "side": side})
    return out


def _yin(o, dm):
    """How far from the middle of the panel a bar of diameter dm sits just
    inside the mesh layers (or just outside a single central layer)."""
    d1, d2 = o["mh_dm"], o["mv_dm"]
    if not o["m_on"]:
        return max(dm / 2.0 + 1.0, o["T"] / 4.0)
    if o["m_place"] == u"centre":
        return (d1 + d2) / 2.0 + dm / 2.0
    d_first = d1 if o["m_outer"] == u"h" else d2
    inner = o["m_gap"] / 2.0 if o.get("m_gap") is not None else o["T"] / 2.0 - o["face_cover"] - d1 - d2
    return max(inner - dm / 2.0, dm / 2.0 + 1.0)


# ── CORE LOGIC: the layout, no Revit ────────────────────────────────────────

def layout_names():
    return [(k, n) for k, n, _d in LAYOUTS]


def layout_info(key):
    """(name, defaults) of a layout; the first one when unknown."""
    for k, n, d in LAYOUTS:
        if k == key:
            return n, d
    return LAYOUTS[0][1], LAYOUTS[0][2]


def layout(o):
    """Where every bar goes, in the panel's frame (mm). See numbers() for o.

    Returns a dict: "L", "H", "T", "openings", and the bars:
      "mesh":   [{dir, y, dm, side, a, b, p0, p1, n}]   one set of n bars of one layer: bars
                run a..b along their direction, first at p0 and last at p1 across
      "trim":   [{pts, y, dm, kind}]                    straight bars (trim, diagonals, edge, lifting)
      "starter":[{x0, x1, n, z0, z1, y, dm}]
      "ligature":[{z0, z1, n, pts, dm}]                 plan loops, pts the corners (x, y)
    """
    L, H, T = o["L"], o["H"], o["T"]
    ec = o["edge_cover"]
    opens = list(o.get("openings") or [])
    outline = o.get("outline")
    polys = o.get("open_polys") or {}
    plan = {"L": L, "H": H, "T": T, "openings": opens, "mesh": [], "trim": [],
            "starter": [], "ligature": [], "insert": []}

    # --- mesh ---
    if o["m_on"]:
        for ly in _layers(o):
            dm = ly["dm"]
            if dm <= 0:
                continue
            if ly["dir"] == u"h":
                sp = o["mh_sp"]
                items = []
                for z in _centre_positions(max(ec + dm / 2.0, o.get("mh_o1", 0.0)), H - max(ec + dm / 2.0, o.get("mh_o2", 0.0)), sp):
                    blocks = []
                    for b_ in opens:
                        if b_[2] - ec <= z <= b_[3] + ec:
                            hp = polys.get(tuple(round(v, 1) for v in b_))
                            if hp:
                                blocks.extend((a - ec, c + ec) for a, c in _spans(hp, z, u"z", b_[0], b_[1]))
                            else:
                                blocks.append((b_[0] - ec, b_[1] + ec))
                    segs = []
                    for xa, xb in _spans(outline, z, u"z", -L / 2.0, L / 2.0):
                        segs.extend(_free(xa + ec, xb - ec, blocks))
                    items.append((z, tuple((round(a, 1), round(b, 1)) for a, b in segs)))
                for p0, p1, n, segs in wr.runs(items):
                    for a, b in segs:
                        plan["mesh"].append({"dir": u"h", "y": ly["y"], "dm": dm, "side": ly["side"],
                                             "a": a, "b": b, "p0": p0, "p1": p1, "n": n})
            else:
                sp = o["mv_sp"]
                items = []
                for x in _centre_positions(-L / 2.0 + max(ec + dm / 2.0, o.get("mv_o1", 0.0)), L / 2.0 - max(ec + dm / 2.0, o.get("mv_o2", 0.0)), sp):
                    blocks = []
                    for b_ in opens:
                        if b_[0] - ec <= x <= b_[1] + ec:
                            hp = polys.get(tuple(round(v, 1) for v in b_))
                            if hp:
                                blocks.extend((a - ec, c + ec) for a, c in _spans(hp, x, u"x", b_[2], b_[3]))
                            else:
                                blocks.append((b_[2] - ec, b_[3] + ec))
                    segs = []
                    for za, zb in _spans(outline, x, u"x", 0.0, H):
                        segs.extend(_free(za + ec, zb - ec, blocks))
                    items.append((x, tuple((round(a, 1), round(b, 1)) for a, b in segs)))
                for p0, p1, n, segs in wr.runs(items):
                    for a, b in segs:
                        plan["mesh"].append({"dir": u"v", "y": ly["y"], "dm": dm, "side": ly["side"],
                                             "a": a, "b": b, "p0": p0, "p1": p1, "n": n})

    # --- opening trim and corner diagonals ---
    if o["t_on"] and o["t_dm"] > 0:
        dm, gap, ext = o["t_dm"], o["t_gap"], o["t_ext"]
        y = _yin(o, dm)
        off = gap + dm / 2.0
        corner = 0
        for x0, x1, z0, z1 in opens:
            has_sill = z0 - off >= ec + 50.0
            xa, xb = max(x0 - off - ext, -L / 2.0 + ec), min(x1 + off + ext, L / 2.0 - ec)
            za = z0 - off - ext if has_sill else ec
            za, zb = max(za, ec), min(z1 + off + ext, H - ec)
            bars = []
            if z1 + off <= H - ec:
                bars.append(((xa, z1 + off), (xb, z1 + off), u"head"))
            if has_sill:
                bars.append(((xa, z0 - off), (xb, z0 - off), u"sill"))
            for xj, kind in ((x0 - off, u"jamb"), (x1 + off, u"jamb")):
                if -L / 2.0 + ec <= xj <= L / 2.0 - ec:
                    bars.append(((xj, za), (xj, zb), kind))
            for a, b, kind in bars:
                for sy in (1, -1):
                    plan["trim"].append({"pts": [a, b], "y": sy * y, "dm": dm, "kind": kind})
            if o["t_diag"]:
                half = o["t_dlen"] / 2.0 / math.sqrt(2.0)
                corners = [(x0, z1, 1, -1, 1), (x1, z1, -1, 1, 1)]
                if has_sill:
                    corners += [(x0, z0, -1, -1, -1), (x1, z0, 1, 1, -1)]
                sh = o.get("t_doff", 75.0) / math.sqrt(2.0)     # stands off the corner, out into the wall
                for cx, cz, s, ox, oz in corners:
                    cx, cz = cx + ox * sh, cz + oz * sh
                    a, b = (cx - half, cz - s * half), (cx + half, cz + s * half)
                    if all(-L / 2.0 + ec <= p[0] <= L / 2.0 - ec and ec <= p[1] <= H - ec for p in (a, b)):
                        plan["trim"].append({"pts": [a, b], "y": (1 if corner % 2 == 0 else -1) * y,
                                             "dm": dm, "kind": u"diag"})
                    corner += 1

    # --- edge bars ---
    if o["e_on"] and o["e_dm"] > 0:
        dm = o["e_dm"]
        y = _yin(o, dm)
        inset = ec + max(o["mh_dm"], o["mv_dm"]) + dm / 2.0 + 5.0
        where = o["e_where"]
        if outline:
            env = _envelope(outline, -L / 2.0 + inset, L / 2.0 - inset, H)
            edges = [((env[k][0], env[k][1] - inset), (env[k + 1][0], env[k + 1][1] - inset), y) for k in range(len(env) - 1)]
        else:
            edges = [((-L / 2.0 + inset, H - inset), (L / 2.0 - inset, H - inset), y)]
        if where in (u"all", u"top_sides"):
            for sx in (-1, 1):
                xe = sx * (L / 2.0 - inset)
                for za, zb in _spans(outline, xe, u"x", 0.0, H):
                    edges.append(((xe, za + inset), (xe, zb - inset), -y))
        if where == u"all":
            for xa, xb in _spans(outline, inset, u"z", -L / 2.0, L / 2.0):
                edges.append(((xa + inset, inset), (xb - inset, inset), y))
        edges = [e for e in edges if _seg(e[0], e[1]) >= 60.0]
        for a, b, yy in edges:
            plan["trim"].append({"pts": [a, b], "y": yy, "dm": dm, "kind": u"edge"})

    # --- starter bars from the bottom edge ---
    if o["s_on"] and o["s_dm"] > 0:
        dm = o["s_dm"]
        y = 0.0 if o["m_on"] and o["m_place"] != u"centre" else _yin(o, dm)
        items = []
        for x in _positions(-L / 2.0 + EDGE, L / 2.0 - EDGE, o["s_sp"]):
            hit = any(x0 - dm <= x <= x1 + dm and z0 < o["s_embed"] for x0, x1, z0, z1 in opens)
            items.append((x, not hit))
        for p0, p1, n, ok in wr.runs(items):
            if ok:
                plan["starter"].append({"x0": p0, "x1": p1, "n": n, "z0": -o["s_proj"],
                                        "z1": o["s_embed"], "y": y, "dm": dm})

    # --- joint ligatures: U-bars at the side edges, flat in plan or upright ---
    # The gap of the U fits the bars it hooks but never goes under the bar's
    # bend diameter. When the room between the layers is too thin for that, the
    # U turns upright (in the face's plane), where the gap is free.
    if o["g_on"] and o["g_dm"] > 0:
        dm = o["g_dm"]
        bend = o.get("g_bend", 0.0) + 1.0
        y = _yin(o, dm)
        y_need = (bend + dm) / 2.0
        room = o["T"] / 2.0 - o["face_cover"] - dm / 2.0
        want = o.get("g_orient", u"auto")
        if want == u"up":
            upright = True
        elif want == u"flat":
            upright = False
        else:
            upright = y < y_need and y_need > room
        if not upright:
            y = min(max(y, y_need), max(room, y))
        gap = max(bend + dm, 2.0 * y)
        ys_up = ([0.0] if (not o["m_on"] or o["m_place"] == u"centre") else [room, -room])
        for side, s in ((u"left", -1), (u"right", 1)):
            if o["g_sides"] not in (u"both", side):
                continue
            xin, xout = s * (L / 2.0 - o["g_embed"]), s * (L / 2.0 + o["g_proj"])
            Hs = _top(outline, s * (L / 2.0 - 1.0), H) if outline else H
            if Hs - EDGE < EDGE:
                continue
            if not upright:
                zs = _positions(EDGE, Hs - EDGE, o["g_sp"])
                plan["ligature"].append({"z0": zs[0], "z1": zs[-1], "n": len(zs), "dm": dm, "side": side,
                                         "pts": [(xin, y), (xout, y), (xout, -y), (xin, -y)]})
            else:
                zs = _positions(EDGE, max(Hs - EDGE - gap, EDGE), o["g_sp"])
                plan["ligature"].append({"z0": zs[0], "z1": zs[-1], "n": len(zs) * len(ys_up), "dm": dm, "side": side,
                                         "orient": u"up", "zs": zs, "ys": ys_up,
                                         "pts": [(xin, 0.0), (xout, 0.0), (xout, gap), (xin, gap)]})

    # --- lifting inserts and their crossed stiffeners ---
    if o["k_on"] and o["k_dm"] > 0:
        dm = o["k_dm"]
        y = _yin(o, dm)
        n = int(o["k_n"])
        span = L / 2.0 - o["k_side"]
        xs = [-span, span] if n == 2 else _spread(-span, span, n)
        half = o["k_len"] / 2.0 / math.sqrt(2.0)
        z = H - o["k_top"]
        for x in xs:
            plan["insert"].append((x, z))
            for s, yy in ((1, y), (-1, -y)):
                a, b = (x - half, z - s * half), (x + half, z + s * half)
                if all(-L / 2.0 < p[0] < L / 2.0 and 0 < p[1] < H for p in (a, b)):
                    plan["trim"].append({"pts": [a, b], "y": yy, "dm": dm, "kind": u"lift"})
    return plan


def _seg(a, b):
    return math.hypot(b[0] - a[0], b[1] - a[1])


def bar_length(plan):
    """Rough steel per bar group (m): mesh, trim (trim, diagonals, edge),
    starter, ligature, lift."""
    mesh = sum(m["n"] * (m["b"] - m["a"]) for m in plan["mesh"]) / 1000.0
    trim = sum(_seg(*t["pts"]) for t in plan["trim"] if t["kind"] != u"lift") / 1000.0
    lift = sum(_seg(*t["pts"]) for t in plan["trim"] if t["kind"] == u"lift") / 1000.0
    starter = sum(s["n"] * (s["z1"] - s["z0"]) for s in plan["starter"]) / 1000.0
    lig = 0.0
    for g in plan["ligature"]:
        p = g["pts"]
        lig += g["n"] * sum(_seg(p[i], p[i + 1]) for i in range(len(p) - 1))
    return {"mesh": mesh, "trim": trim, "starter": starter, "lig": lig / 1000.0, "lift": lift}


def numbers(opts):
    """The plain numbers layout() needs, from reinforce()'s options (Revit
    types in, diameters in mm out)."""
    o = dict(opts)
    for key in ("mh", "mv", "t", "e", "s", "g", "k"):
        bar = opts.get(key + "_bar")
        o[key + "_dm"] = bar.BarModelDiameter * MM if bar is not None else 0.0
        o[key + "_d"] = bar.BarNominalDiameter * MM if bar is not None else 0.0
        o[key + "_bend"] = bar.StandardBendDiameter * MM if bar is not None else 0.0
    return o


# ── REVIT: making the bars ──────────────────────────────────────────────────

read_wall = wr.read_wall
tagged_bars = lambda doc, host: wr.tagged_bars(doc, host, BAR_TAG)


def remove_bars(doc, host, everything=False):
    """Delete the bars this tool made on a panel (all bars when `everything`).
    Needs an open transaction. Returns how many sets went."""
    return wr.remove_bars(doc, host, BAR_TAG, everything)


def _add(doc, host, bar_type, pts, normal):
    b = wr.bar(doc, host, bar_type, pts, normal)
    wr.tag_bar(b, BAR_TAG)
    return b


def _aim_hook(doc, b, frame, y_v, y_h, flip=False):
    """Turn the 180 degree hook at the top of bar `b` (a vertical bar at y_v) about the bar
    so the centre of its half circle sits on the axis of the horizontal bar at y_h that it
    hooks; the half circle then wraps that bar closely, whatever the offset between them."""
    import math
    par = None
    for p in b.Parameters:
        if p.Definition.Name == u"Rotation At End":
            par = p
    if par is None or par.IsReadOnly:
        return False

    def arc():
        for c in b.GetCenterlineCurves(False, False, False, DB.Structure.MultiplanarOption.IncludeAllMultiplanarCurves, 0):
            if isinstance(c, DB.Arc):
                return c
    a = arc()
    if a is None:
        return False
    r = a.Radius * MM
    s0, s1 = a.GetEndPoint(0), a.GetEndPoint(1)
    cur = math.atan2((s1 - s0).DotProduct(frame.uy), (s1 - s0).DotProduct(frame.ux))
    dy = max(-0.98, min(0.98, (y_h - y_v) / r))
    dx = math.sqrt(1.0 - dy * dy) * (-1.0 if y_v > 0 else 1.0) * (-1.0 if flip else 1.0)
    want = math.atan2(dy, dx)
    delta = want - cur
    base = par.AsDouble()
    for sign in (1.0, -1.0):
        par.Set((base + sign * delta) % (2 * math.pi))
        doc.Regenerate()
        a2 = arc()
        e = a2.GetEndPoint(1) - a2.GetEndPoint(0)
        got = math.atan2(e.DotProduct(frame.uy), e.DotProduct(frame.ux))
        if abs(math.atan2(math.sin(got - want), math.cos(got - want))) < 0.02:
            return True
    return False


def reinforce(doc, host, frame, opts):
    """Add the bars to a panel. Needs an open transaction. opts are the
    window's (mm, Revit types); the panel's size and openings come from
    Revit. Returns what was made, as bars: {"mesh", "trim", "starter",
    "ligature"}."""
    o = numbers(opts)
    o["L"], o["T"], o["H"] = frame.length, frame.thickness, frame.height
    o["openings"] = wr.openings(doc, host, frame)
    o["open_polys"] = wr.hole_polys(doc, host, frame)
    try:
        o["outline"] = wr.outline(doc, host, frame)
    except Exception:
        o["outline"] = None
    plan = layout(o)
    wr.set_covers(doc, host, o["face_cover"], o["edge_cover"])
    made = {"mesh": 0, "trim": 0, "starter": 0, "ligature": 0}
    hooked_bars = []
    ux, uy, Z = frame.ux, frame.uy, DB.XYZ.BasisZ
    kinds = {u"head": "t_bar", u"sill": "t_bar", u"jamb": "t_bar", u"diag": "t_bar",
             u"edge": "e_bar", u"lift": "k_bar"}
    for m in plan["mesh"]:
        if m["dir"] == u"h":
            b = _add(doc, host, opts["mh_bar"], [frame.p(m["a"], m["y"], m["p0"]),
                                                 frame.p(m["b"], m["y"], m["p0"])], Z)
            wr.layout_set(b, Z, Z, m["n"], m["p1"] - m["p0"])
        else:
            hook = opts.get("mv_hook")
            hooked = (hook is not None and o["m_on"] and m["y"] != 0
                      and m["b"] >= o["H"] - o["edge_cover"] - 1.0)
            pts = [frame.p(m["p0"], m["y"], m["a"]), frame.p(m["p0"], m["y"], m["b"])]
            if hooked:
                R = wr.RebarHookOrientation
                b = wr.bar(doc, host, opts["mv_bar"], pts, ux, hook, R.Right)
                wr.tag_bar(b, BAR_TAG)
            else:
                b = _add(doc, host, opts["mv_bar"], pts, ux)
            wr.layout_set(b, ux, ux, m["n"], m["p1"] - m["p0"])
            if hooked:
                hooked_bars.append((b, m))
        made["mesh"] += m["n"]
    for t in plan["trim"]:
        (xa, za), (xb, zb) = t["pts"]
        _add(doc, host, opts[kinds[t["kind"]]], [frame.p(xa, t["y"], za), frame.p(xb, t["y"], zb)], uy)
        made["trim"] += 1
    for s in plan["starter"]:
        b = _add(doc, host, opts["s_bar"], [frame.p(s["x0"], s["y"], s["z0"]),
                                            frame.p(s["x0"], s["y"], s["z1"])], ux)
        wr.layout_set(b, ux, ux, s["n"], s["x1"] - s["x0"])
        made["starter"] += s["n"]
    for g in plan["ligature"]:
        if g.get("orient") == u"up":
            for yy in g["ys"]:
                for z in g["zs"]:
                    _add(doc, host, opts["g_bar"], [frame.p(x, yy, z + zz) for x, zz in g["pts"]], uy)
                    made["ligature"] += 1
            continue
        b = _add(doc, host, opts["g_bar"], [frame.p(x, y, g["z0"]) for x, y in g["pts"]], Z)
        wr.layout_set(b, Z, Z, g["n"], g["z1"] - g["z0"])
        made["ligature"] += g["n"]
    doc.Regenerate()
    # the top hook turns about the bar so its half circle is centred on the horizontal bar beside it
    hy = dict((m["side"], m["y"]) for m in plan["mesh"] if m["dir"] == u"h")
    R = wr.RebarHookOrientation
    half = frame.length / 2.0

    def reach(b, i):
        """How far (x from the wall's centre) the bar at position i reaches, hook included: (min, max)."""
        t = b.GetShapeDrivenAccessor().GetBarPositionTransform(i)
        xs = []
        for c in b.GetCenterlineCurves(False, False, False, DB.Structure.MultiplanarOption.IncludeAllMultiplanarCurves, 0):
            pts = [c.GetEndPoint(0), c.GetEndPoint(1)] + ([c.Evaluate(0.5, True)] if isinstance(c, DB.Arc) else [])
            xs.extend(frame.to_frame(t.OfPoint(q))[0] for q in pts)
        return min(xs), max(xs)

    def make(m, p0, p1, n, flip):
        pts = [frame.p(p0, m["y"], m["a"]), frame.p(p0, m["y"], m["b"])]
        b = wr.bar(doc, host, opts["mv_bar"], pts, ux, opts.get("mv_hook"), R.Right)
        wr.tag_bar(b, BAR_TAG)
        wr.layout_set(b, ux, ux, n, p1 - p0)
        doc.Regenerate()
        if m["side"] in hy:
            _aim_hook(doc, b, frame, m["y"], hy[m["side"]], flip)
        return b

    for b, m in hooked_bars:
        if m["side"] not in hy:
            continue
        _aim_hook(doc, b, frame, m["y"], hy[m["side"]])
        n = m["n"]
        first_out = reach(b, 0)[0] < -half - 0.5 or reach(b, 0)[1] > half + 0.5
        last_out = reach(b, n - 1)[0] < -half - 0.5 or reach(b, n - 1)[1] > half + 0.5
        if not (first_out or last_out):
            continue
        # a hook that would stick out past the wall's edge turns the other way: that bar is laid on its own
        doc.Delete(b.Id)
        step = (m["p1"] - m["p0"]) / float(n - 1) if n > 1 else 0.0
        q0, q1, rest = m["p0"], m["p1"], n
        if first_out:
            make(m, m["p0"], m["p0"], 1, True)
            q0, rest = m["p0"] + step, rest - 1
        if last_out and n > 1:
            make(m, m["p1"], m["p1"], 1, True)
            q1, rest = m["p1"] - step, rest - 1
        if rest >= 1:
            make(m, q0, q1, rest, False)
    return made
