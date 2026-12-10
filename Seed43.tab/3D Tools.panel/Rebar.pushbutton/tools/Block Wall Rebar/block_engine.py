# -*- coding: utf-8 -*-
"""Block wall reinforcing: native Revit rebar hosted on a straight
reinforced concrete masonry wall.

Everything is set out in the wall's own frame, in mm (see Snippets._wall_rebar):
x along the wall from its centre, y across it, z up from its base.

layout() is pure arithmetic (no Revit): the window draws from it and
reinforce() builds from it, so the drawing and the model cannot disagree.

A wall gets, each switched on or off:
  - vertical bars in the cores: at a set spacing between a bar near each
    wall end and a bar either side of every opening;
  - horizontal bond beam bars at a set course spacing and in the top course,
    broken at openings;
  - shorter vertical bars over and under each opening, stopping a set
    distance from its head and sill;
  - at each free wall end (optional), the end bar and a second bar near it
    with links round the two up the height (a block end detail);
  - lintel bars over each opening (and sill bars under it), reaching a
    bearing past each jamb;
  - L-bars at corners, and at T-junctions turned alternately each way,
    lapping the bond beam bars.

Bars made here carry BAR_TAG in their Comments, so an update replaces only
the bars this tool made and leaves hand-drawn bars alone.
"""
import math

from Autodesk.Revit import DB
from Snippets import _wall_rebar as wr

__all__ = ["LAYOUTS", "layout_names", "layout_info", "numbers", "layout", "bar_length",
           "reinforce", "remove_bars", "tagged_bars", "read_wall", "BAR_TAG", "MM", "COURSE"]

# ── CONSTANTS ───────────────────────────────────────────────────────────────

MM = wr.MM
BAR_TAG = u"Seed43 Block Wall Rebar"
COURSE = 200.0              # mm: one block course
END_COVER = 50.0            # mm: the first and last end link from the base and the top
LINK_HOOK = 50.0            # mm: the short return leg at each end of a lintel link
LINK_WIDTH = 60.0           # mm: a lintel link, across the wall
BOND_GAP = 50.0             # mm: a bond bar stops this far short of an opening or a free end

# --- Layouts ---
# (key, name in the list, defaults). Standard 190 series concrete masonry
# details, one bar in the core.
LAYOUTS = [
    (u"block_800", u"190 block - cores at 800, bond beams at 800",
     {"v_on": True, "v_bar": u"HD12", "v_sp": u"800", "v_end": u"100", "v_below": u"0",
      "v_top": u"100", "jamb_off": u"100", "v_head": u"40",
      "e_on": False, "e_gap": u"200", "e_bar": u"HD10", "e_sp": u"100",
      "h_on": True, "h_bar": u"HD12", "h_count": u"1", "h_every": u"800", "h_top": True, "h_end": u"50",
      "l_on": True, "l_bar": u"HD16", "l_count": u"2", "l_bearing": u"600", "l_sill": False, "l_gap": u"120", "l_head": u"40",
      "l_link": False, "lk_bar": u"HD10", "lk_sp": u"100",
      "c_on": True, "c_leg": u"600"}),
    (u"block_400", u"190 block - cores at 400, bond beams at 600",
     {"v_on": True, "v_bar": u"HD12", "v_sp": u"400", "v_end": u"100", "v_below": u"0",
      "v_top": u"100", "jamb_off": u"100", "v_head": u"40",
      "e_on": False, "e_gap": u"200", "e_bar": u"HD10", "e_sp": u"100",
      "h_on": True, "h_bar": u"HD12", "h_count": u"1", "h_every": u"600", "h_top": True, "h_end": u"50",
      "l_on": True, "l_bar": u"HD16", "l_count": u"2", "l_bearing": u"600", "l_sill": False, "l_gap": u"120", "l_head": u"40",
      "l_link": False, "lk_bar": u"HD10", "lk_sp": u"100",
      "c_on": True, "c_leg": u"600"}),
    (u"block_retaining", u"190 retaining wall - cores at 400, bond beams at 400, 2 bars",
     {"v_on": True, "v_bar": u"HD16", "v_sp": u"400", "v_end": u"100", "v_below": u"600",
      "v_top": u"100", "jamb_off": u"100", "v_head": u"40",
      "e_on": False, "e_gap": u"200", "e_bar": u"HD10", "e_sp": u"100",
      "h_on": True, "h_bar": u"HD12", "h_count": u"2", "h_every": u"400", "h_top": True, "h_end": u"50",
      "l_on": True, "l_bar": u"HD16", "l_count": u"2", "l_bearing": u"600", "l_sill": False, "l_gap": u"120", "l_head": u"40",
      "l_link": False, "lk_bar": u"HD10", "lk_sp": u"100",
      "c_on": True, "c_leg": u"600"}),
]


# ── HELPERS (private to this file) ──────────────────────────────────────────

def _ys(count, dm, avoid=0.0):
    """Where `count` bars (1 or 2) of diameter dm sit across the core: in
    the middle, or a pair either side of it (clear of `avoid`)."""
    if count <= 1:
        return [0.0]
    a = dm / 2.0 + 10.0 + avoid
    return [-a, a]


def _free(lo, hi, blocks):
    """The parts of lo..hi not covered by `blocks` [(x0, x1)]."""
    out = []
    cursor = lo
    for x0, x1 in sorted(blocks):
        if x0 > cursor:
            out.append((cursor, min(x0, hi)))
        cursor = max(cursor, x1)
    if cursor < hi:
        out.append((cursor, hi))
    return [(a, b) for a, b in out if b - a >= wr.MIN_PIECE]


def _across(opens, margin):
    """Openings as x blocks, each grown by `margin`, merged where they touch."""
    spans = sorted((x0 - margin, x1 + margin) for x0, x1, _z0, _z1 in opens)
    out = []
    for a, b in spans:
        if out and a <= out[-1][1]:
            out[-1] = (out[-1][0], max(out[-1][1], b))
        else:
            out.append((a, b))
    return out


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
    """Where every bar goes, in the wall's frame (mm). See numbers() for o.

    Returns a dict: "L", "H", "T", "openings", and the bars:
      "vert":   [{x0, x1, n, z0, z1, dm, over}] one set of n bars from x0 to x1 (over: over or under an opening)
      "endlink": [{xo, xi, n, z0, z1, w, h, dm}] links round an end bar (xo) and the bar near it (xi)
      "horiz":  [{z, xa, xb, ys, dm}]          bond beam bars (ys: the 1 or 2 positions across)
      "lintel": [{z, xa, xb, ys, dm, kind}]    lintel and sill bars (a pair is two, one above the other)
      "link":   [{xa, xb, n, z0, z1, w, h, dm}]   links, open one side with return legs round a lintel pair or bar
      "corner": [{z, pts, ys, dm}]             L-bars, pts the bend points (x, y)
    """
    L, H, T = o["L"], o["H"], o["T"]
    opens = list(o.get("openings") or [])
    left, right = -L / 2.0, L / 2.0
    plan = {"L": L, "H": H, "T": T, "openings": opens, "vert": [], "horiz": [],
            "lintel": [], "link": [], "endlink": [], "corner": []}
    joins = o.get("joins") or {}

    # --- vertical bars: zones between the wall ends and the openings ---
    if o["v_on"] and o["v_dm"] > 0:
        sp = o["v_sp"]
        bounds = [(left, right)]
        for a, b in _across(opens, 0.0):
            lo, hi = bounds.pop()
            bounds.extend([(lo, a), (b, hi)])
        z0, z1 = -o["v_below"], H - o["v_top"]
        ends = o.get("e_on") and o.get("e_gap", 0) > 0
        for k, (a, b) in enumerate(bounds):
            at_l, at_r = a <= left + 1e-6, b >= right - 1e-6
            xa = a + (o["v_end"] if at_l else o["jamb_off"])
            xb = b - (o["v_end"] if at_r else o["jamb_off"])
            if xb < xa - 1e-6:
                continue
            # an end detail: the end bar alone, then the zone starts at its partner
            for here, sign in ((at_l and not joins.get(0), 1), (at_r and not joins.get(1), -1)):
                if not (here and ends and xb - xa > o["e_gap"] + 1.0):
                    continue
                xo = xa if sign > 0 else xb
                xi = xo + sign * o["e_gap"]
                plan["vert"].append({"x0": xo, "x1": xo, "n": 1, "z0": z0, "z1": z1, "dm": o["v_dm"],
                                     "over": False})
                if o.get("e_dm", 0) > 0 and o.get("e_sp", 0) > 0:
                    zl0, zl1 = max(z0, 0.0) + END_COVER, z1 - END_COVER
                    n = int((zl1 - zl0) // o["e_sp"]) + 1
                    plan["endlink"].append({"xo": xo, "xi": xi, "n": n, "z0": zl0, "z1": zl0 + (n - 1) * o["e_sp"],
                                            "w": LINK_WIDTH, "h": min(150.0, o["e_gap"] / 2.0 - 20.0),
                                            "dm": o["e_dm"], "pad": (o["v_dm"] + o["e_dm"]) / 2.0})
                if sign > 0:
                    xa = xi
                else:
                    xb = xi
            n = int(math.ceil((xb - xa) / sp - 1e-6)) + 1 if xb - xa > 1e-6 else 1
            plan["vert"].append({"x0": xa, "x1": xb, "n": n, "z0": z0, "z1": z1, "dm": o["v_dm"],
                                 "over": False})
        # over and under each opening: bars between the jamb bars, at the spacing
        for x0, x1, oz0, oz1 in opens:
            xa, xb = x0 - o["jamb_off"], x1 + o["jamb_off"]
            m = int(math.ceil((xb - xa) / sp - 1e-6)) - 1          # bars between the two jamb bars
            if m < 1:
                continue
            step = (xb - xa) / float(m + 1)
            for za, zb in ((oz1 + o["v_head"], z1), (z0, oz0 - o["v_head"])):
                if zb - za >= COURSE:
                    plan["vert"].append({"x0": xa + step, "x1": xb - step, "n": m, "z0": za, "z1": zb,
                                         "dm": o["v_dm"], "over": True})

    # --- bond beam heights: every h_every up, then the top course ---
    zs = []
    if o["h_on"] and o["h_dm"] > 0 and o["h_every"] > 0:
        z = o["h_every"] - COURSE / 2.0
        while z < H - COURSE / 2.0 - 1.0:
            zs.append(z)
            z += o["h_every"]
        if o["h_top"]:
            # the top course's bond beam stands in for a regular one just under it
            top = H - COURSE / 2.0
            zs = [z for z in zs if top - z >= o["h_every"] / 2.0]
            zs.append(top)
        elif not zs and H > COURSE:
            zs.append(H - COURSE / 2.0)
    ys_bond = _ys(int(o["h_count"]), o["h_dm"])
    free_l = bool(joins.get(0))         # a joined end: the bars run to the end
    free_r = bool(joins.get(1))
    # --- bond beam bars: broken at the openings the height passes through ---
    for z in zs:
        blocks = _across([op for op in opens if op[2] - 1.0 < z < op[3] + 1.0], BOND_GAP)
        lo = left + (0.0 if free_l else o["h_end"])
        hi = right - (0.0 if free_r else o["h_end"])
        for a, b in _free(lo, hi, blocks):
            plan["horiz"].append({"z": z, "xa": a, "xb": b, "ys": ys_bond, "dm": o["h_dm"]})

    # --- lintel bars over each opening, sill bars under it ---
    if o["l_on"] and o["l_dm"] > 0:
        pair = int(o["l_count"]) > 1
        for x0, x1, z0, z1 in opens:
            for kind, z in ((u"lintel", z1 + o["l_head"]),
                            (u"sill", z0 - COURSE / 2.0 if o["l_sill"] and z0 >= COURSE * 1.5 else None)):
                if z is None or z > H - 1.0:
                    continue
                xa = max(x0 - o["l_bearing"], left + o["h_end"])
                xb = min(x1 + o["l_bearing"], right - o["h_end"])
                if xb - xa >= wr.MIN_PIECE:
                    # a pair sits one above the other, the lowest l_head over the opening's head
                    zs_l = [z, z + o["l_gap"]] if (pair and kind == u"lintel") else [z]
                    for zb in zs_l:
                        plan["lintel"].append({"z": zb, "xa": xa, "xb": xb, "ys": [0.0],
                                               "dm": o["l_dm"], "kind": kind})
                    if kind == u"lintel" and o.get("l_link") and o.get("lk_dm", 0) > 0 and o.get("lk_sp", 0) > 0:
                        pad = o["l_dm"] / 2.0 + o["lk_dm"]
                        n = int((xb - xa) // o["lk_sp"]) + 1
                        plan["link"].append({"xa": xa, "xb": xa + (n - 1) * o["lk_sp"], "n": n,
                                             "z0": min(zs_l) - pad, "z1": max(zs_l) + pad,
                                             "w": LINK_WIDTH, "h": LINK_HOOK, "dm": o["lk_dm"]})

    # --- corner and tee L-bars lapping the bond beam bars ---
    if o["c_on"] and o["h_dm"] > 0:
        for end, sign in ((0, -1), (1, 1)):
            items = joins.get(end) or []
            if not items:
                continue
            for i, z in enumerate(zs):
                if items[0][0] == u"tee":
                    item = items[i % len(items)]
                else:
                    item = items[0]
                _kind, dx, dy, t = item
                cx = sign * (L / 2.0 - t / 2.0)
                for y in ys_bond:
                    plan["corner"].append({"z": z, "ys": [y], "dm": o["h_dm"], "pts": [
                        (cx - sign * o["c_leg"], y), (cx, y),
                        (cx + dx * o["c_leg"], y + dy * o["c_leg"])]})
    return plan


def bar_length(plan):
    """Rough steel per bar group (m): {"vert", "horiz", "lintel", "corner"}
    mapped to (length m, kg) is done by the window; this gives lengths."""
    v = sum(s["n"] * (s["z1"] - s["z0"]) for s in plan["vert"]) / 1000.0
    h = sum(len(b["ys"]) * (b["xb"] - b["xa"]) for b in plan["horiz"]) / 1000.0
    l = sum(len(b["ys"]) * (b["xb"] - b["xa"]) for b in plan["lintel"]) / 1000.0
    lk = sum(k["n"] * (k["w"] * 2.0 + k["z1"] - k["z0"] + 2.0 * k["h"]) for k in plan["link"]) / 1000.0
    el = sum(k["n"] * (k["w"] * 2.0 + 2.0 * abs(k["xi"] - k["xo"]) + 2.0 * k["h"]) for k in plan["endlink"]) / 1000.0
    c = 0.0
    for b in plan["corner"]:
        p = b["pts"]
        c += sum(math.hypot(p[i + 1][0] - p[i][0], p[i + 1][1] - p[i][1]) for i in range(len(p) - 1))
    return {"vert": v, "horiz": h, "lintel": l, "link": lk, "endlink": el, "corner": c / 1000.0}


def numbers(opts):
    """The plain numbers layout() needs, from reinforce()'s options (Revit
    types in, diameters in mm out)."""
    o = dict(opts)
    for key in ("v", "h", "l", "lk", "e"):
        bar = opts.get(key + "_bar")
        o[key + "_dm"] = bar.BarModelDiameter * MM if bar is not None else 0.0
        o[key + "_d"] = bar.BarNominalDiameter * MM if bar is not None else 0.0
    return o


# ── REVIT: making the bars ──────────────────────────────────────────────────

read_wall = wr.read_wall
tagged_bars = lambda doc, host: wr.tagged_bars(doc, host, BAR_TAG)


def remove_bars(doc, host, everything=False):
    """Delete the bars this tool made on a wall (all bars when `everything`).
    Needs an open transaction. Returns how many sets went."""
    return wr.remove_bars(doc, host, BAR_TAG, everything)


def _add(doc, host, bar_type, pts, normal):
    b = wr.bar(doc, host, bar_type, pts, normal)
    wr.tag_bar(b, BAR_TAG)
    return b


def reinforce(doc, host, frame, opts):
    """Add the bars to a wall. Needs an open transaction. opts are the
    window's (mm, Revit types); the wall's size, openings and joined walls
    come from Revit. Returns what was made: {"vert": n, "horiz": n,
    "lintel": n, "corner": n} (bars, sets counted by their bars)."""
    o = numbers(opts)
    o["L"], o["T"], o["H"] = frame.length, frame.thickness, frame.height
    o["openings"] = wr.openings(doc, host, frame)
    o["joins"] = wr.joins(doc, host, frame)
    plan = layout(o)
    made = {"vert": 0, "horiz": 0, "lintel": 0, "link": 0, "endlink": 0, "corner": 0}
    ux, Z = frame.ux, DB.XYZ.BasisZ
    for s in plan["vert"]:
        b = _add(doc, host, opts["v_bar"], [frame.p(s["x0"], 0, s["z0"]), frame.p(s["x0"], 0, s["z1"])], ux)
        wr.layout_set(b, ux, ux, s["n"], s["x1"] - s["x0"])
        made["vert"] += s["n"]
    for key, bar_key in (("horiz", "h_bar"), ("lintel", "l_bar")):
        for s in plan[key]:
            for y in s["ys"]:
                _add(doc, host, opts[bar_key], [frame.p(s["xa"], y, s["z"]), frame.p(s["xb"], y, s["z"])], Z)
                made[key] += 1
    for s in plan["link"]:
        w2 = s["w"] / 2.0
        # open at one side with a short return leg at each end, as a beam stirrup is drawn
        loop = [frame.p(s["xa"], -w2, s["z0"] + s["h"]), frame.p(s["xa"], -w2, s["z0"]),
                frame.p(s["xa"], w2, s["z0"]), frame.p(s["xa"], w2, s["z1"]),
                frame.p(s["xa"], -w2, s["z1"]), frame.p(s["xa"], -w2, s["z1"] - s["h"])]
        b = _add(doc, host, opts["lk_bar"], loop, ux)
        wr.layout_set(b, ux, ux, s["n"], s["xb"] - s["xa"])
        made["link"] += s["n"]
    for s in plan["endlink"]:
        # flat round the two end bars, open in the middle of one side, short legs turned in
        w2, d = s["w"] / 2.0, 1.0 if s["xi"] > s["xo"] else -1.0
        pad = s["pad"]                  # the link's centre line clear round the bars
        xo, xi = s["xo"] - d * pad, s["xi"] + d * pad
        loop = [frame.p(xo + d * s["h"], w2, s["z0"]), frame.p(xo, w2, s["z0"]), frame.p(xo, -w2, s["z0"]),
                frame.p(xi, -w2, s["z0"]), frame.p(xi, w2, s["z0"]), frame.p(xi - d * s["h"], w2, s["z0"])]
        b = _add(doc, host, opts["e_bar"], loop, Z)
        wr.layout_set(b, Z, Z, s["n"], s["z1"] - s["z0"])
        made["endlink"] += s["n"]
    for s in plan["corner"]:
        pts = [frame.p(x, y, s["z"]) for x, y in s["pts"]]
        _add(doc, host, opts["h_bar"], pts, Z)
        made["corner"] += 1
    doc.Regenerate()
    return made
