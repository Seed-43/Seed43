# -*- coding: utf-8 -*-
"""The stair's arithmetic, without Revit: the stair's sizes, its section
outline and where each bar goes in that section (mm, x along the run, z up).

The New Rebar window draws from this and the Revit layer builds from the
stair engines, which use the same formulas. Pure Python, so it also runs in
plain CPython for tests.
"""
from __future__ import division

import math

__all__ = ["plan", "profile", "min_waist", "layout", "bar_numbers"]

HOOK_LENGTH = 120.0     # the footing hook's straight leg, mm


# ── STAIR SIZES AND OUTLINE ─────────────────────────────────────────────────

def plan(rise, riser_max, going, waist, landing, risers=None, top_landing=None):
    """Work out the stair from the sizes. Returns a dict (mm, degrees).

    rise       total height, base to top landing
    risers     number of risers (steps); None works it out from riser_max
    riser_max  largest riser allowed; risers are made equal and no taller
    going      tread depth
    waist      Structural Depth: square to the soffit, from the line through
               the inside corners of the steps
    landing    top landing thickness

    top_landing  the top landing length wanted (TL), or None for the least

    xyz is the top landing length: at least from the top riser face to where
    the soffit reaches the underside of the landing (xyz_min), longer when
    top_landing asks for more.
    """
    if rise <= 0:
        raise ValueError(u"The top must be above the base.")
    if min(riser_max, going, waist, landing) <= 0:
        raise ValueError(u"Riser, going, waist and landing must all be above 0.")
    if risers is None:
        risers = int(math.ceil(rise / riser_max - 1e-6))
    risers = int(risers)
    if risers < 1:
        raise ValueError(u"There must be at least one step.")
    riser = rise / risers
    slope = math.atan2(riser, going)
    treads = risers - 1                       # the top riser lands on the landing
    run_length = treads * going
    soffit_meets = (rise - landing + waist / math.cos(slope)) * going / riser
    exact = max(soffit_meets - run_length, 0.0)
    # Rounded UP to the next 5 mm. Not only for tidiness: with the landing
    # exactly that long the soffit lands on the landing's far bottom edge,
    # and Revit fails the whole stair with "Can't make stairs".
    xyz = math.ceil(exact / 5.0) * 5.0
    if xyz - exact < 0.5:
        xyz += 5.0
    xyz_min = xyz
    if top_landing is not None and top_landing > xyz_min:
        xyz = float(top_landing)
    return {
        "rise": rise, "risers": risers, "riser": riser, "treads": treads,
        "going": going, "waist": waist, "landing": landing,
        "run_length": run_length, "xyz": xyz, "xyz_exact": exact, "xyz_min": xyz_min,
        "angle": math.degrees(slope),
        "over_max": riser > riser_max + 1e-6,
        "soffit_foot": waist / math.cos(slope) * going / riser,
    }



def profile(s):
    """The stair's section as (x, z) points in mm, x along the run from the
    foot of the first riser, z up from the base: up the steps, along the
    landing, back along the landing's underside and down the soffit. The
    soffit is parallel to the steps, so it meets the landing underside at
    x_meet; a landing longer than the least runs flat beyond that."""
    N, r, g = s["risers"], s["riser"], s["going"]
    x_end = s["run_length"] + s["xyz"]
    foot = min(s["soffit_foot"], x_end)
    under = s["rise"] - s["landing"]
    x_meet = min(foot + under * g / r, x_end)
    pts = [(0.0, 0.0)]
    for k in range(1, N + 1):
        pts.append(((k - 1) * g, k * r))
        if k < N:
            pts.append((k * g, k * r))
    pts += [(x_end, s["rise"]), (x_end, under)]
    if x_end - x_meet > 0.01:
        pts.append((x_meet, under))
    pts.append((foot, 0.0))
    return pts



# ── BAR LAYOUT ──────────────────────────────────────────────────────────────

def min_waist(o):
    """The thinnest slope (SD, mm) that fits the bars: the clear below the
    step corners, the bar across, the main bar under it and the soffit
    cover, all square to the slope, rounded up to the next 5 mm."""
    need = o["corner_clear"] + o["main_dm"] + o["dist_dm"] + o["cover_soffit"]
    return math.ceil(need / 5.0 - 1e-9) * 5.0



def _in_bend(vertex, u1, u2, bend, dm, dd):
    """Centre of a bar across sitting in the inside of a bend, touching the
    bent bar. vertex is where the two straight legs would meet, u1 and u2
    unit vectors along the legs away from it, bend the inside bend
    diameter, dm and dd the two bars' diameters."""
    bx, bz = u1[0] + u2[0], u1[1] + u2[1]
    n = math.hypot(bx, bz)
    bx, bz = bx / n, bz / n
    half = math.acos(max(-1.0, min(1.0, u1[0] * u2[0] + u1[1] * u2[1]))) / 2.0
    rc = bend / 2.0 + dm / 2.0              # centreline radius of the bend
    c = dm / 2.0 + dd / 2.0
    if rc >= c:
        dist = rc / math.sin(half) - rc + c   # against the curved part
    else:
        dist = c / math.sin(half)             # against both straight legs
    return (vertex[0] + bx * dist, vertex[1] + bz * dist)



def layout(s, o):
    """Where every bar goes, in the stair's section (mm, x along, z up).

    Pure arithmetic, no Revit: the Rebar tab draws from this and reinforce()
    builds from it, so the picture and the model cannot disagree.

    s  the stair sizes (stair_engine.plan, or read off a stair)
    o  numbers(): covers, corner_clear, lap, main_d / main_dm (nominal and
       model), dist_d / dist_dm and mesh_d (0 when off), main_bend and
       hook_bend (inside diameters), spacings, footing (width, depth) or None

    Up the slope the bars across are the top layer, `corner_clear` below the
    steps' inside corners (measured to their top, square to the slope), with
    the main bar under them and the soffit cover below that. One more bar
    across sits in the inside of each bend, and one in the bottom of the
    hook.
    """
    slope = math.atan2(s["riser"], s["going"])
    t = s["riser"] / s["going"]
    cs, sn = math.cos(slope), math.sin(slope)

    def line_k(inset):
        """k of the line z = t*x + k, `inset` mm above the soffit (square)."""
        return (inset - s["waist"]) / cs

    dm, dd = o["main_dm"], o["dist_dm"]
    cb, ct = o["cover_bottom"], o["cover_top"]
    ce = o.get("cover_end", cb)
    out = {"footing": None, "hook": False, "across": [], "bends": [], "mesh": None}

    # main bars, under the bars across; the steps' inside corners lie on
    # z = t*x, `waist` above the soffit
    k = line_k(s["waist"] - o["corner_clear"] - dd - dm / 2.0)
    # top leg flush with the mesh's bottom bars (same direction), under its top bars
    z_top = s["rise"] - ct - o["mesh_d"] - dm / 2.0
    x_top = (z_top - k) / t
    main = [(x_top + o["lap"], z_top), (x_top, z_top)]
    bends = []
    if dd:
        bends.append(_in_bend((x_top, z_top), (1.0, 0.0), (-cs, -sn),
                              o["main_bend"], dm, dd))
    if o["footing"]:
        fw, fd = o["footing"]
        out["footing"] = (0.0, fw, -fd, 0.0)
        # The U-bar (the main bar's leg down into the footing and its hook):
        # its outer leg sits the side cover (cover_end) in from the footing's
        # outer face, and the bottom of the U the bottom cover (cover_bottom)
        # above the underside. The leg starts where the slope meets it.
        rh = o["hook_bend"] / 2.0 + dm / 2.0                   # centreline radius
        # Revit takes the end of a hooked bar as the outside of the hook,
        # so the end sits on the bottom cover
        z_end = -(fd - cb)
        x_k = ce + dm / 2.0
        # the U (leg, bend and the hook's far leg) must stay inside the footing
        x_k = min(x_k, fw - ce - dm / 2.0 - 2.0 * rh)
        # and the slope must meet the leg at least a bar's width above the U's
        # centre, or the bar has no straight leg: then the leg moves in until it does
        z_low = z_end + dm / 2.0 + rh + dm
        if t * x_k + k < z_low:
            x_k = (z_low - k) / t
            out["side_cover_short"] = True
        z_k = t * x_k + k
        main += [(x_k, z_k), (x_k, z_end)]
        out["hook"] = True
        out["hook_radius"] = rh
        out["hook_centre"] = (x_k + rh, z_end + dm / 2.0 + rh)
        out["hook_length"] = HOOK_LENGTH
        if dd:
            bends.append(_in_bend((x_k, z_k), (cs, sn), (0.0, -1.0),
                                  o["main_bend"], dm, dd))
            # in the bottom of the hook, which turns uphill
            hx, hz = out["hook_centre"]
            bends.append((hx, hz - (rh - dm / 2.0 - dd / 2.0)))
    else:
        # no footing: stop at the soffit, the bottom cover above the base
        x_b = max((cb - k) / t, 0.0)
        main.append((x_b, t * x_b + k))
    out["main"] = main
    out["z_top"] = z_top
    out["bends"] = bends

    out["main_k"] = k

    # bars across up the slope, on top of the main bars, between the bend bars
    if dd:
        k2 = line_k(s["waist"] - o["corner_clear"] - dd / 2.0)
        x_t = bends[0][0]                                   # the top bend bar
        x_b = bends[1][0] if o["footing"] else max((cb - k2) / t, 0.0)
        length = (x_t - x_b) / cs
        if length > 1.0:
            gaps = int(math.ceil(length / o["dist_spacing"] - 1e-6))
            first = 1 if o["footing"] else 0                # the bend bar is the first
            xs = [x_b + (x_t - x_b) * i / float(gaps) for i in range(first, gaps)]
            if len(xs) > 1:
                # Revit lays the set out at a maximum spacing (so a tag reads
                # the spacing), spreading ceil(span / spacing) gaps evenly
                # between the end bars: draw the same bars it will make
                span = (xs[-1] - xs[0]) / cs
                n = int(math.ceil(span / o["dist_spacing"] - 1e-6)) + 1
                xs = [xs[0] + (xs[-1] - xs[0]) * i / float(n - 1) for i in range(n)]
            out["across"] = [(x, t * x + k2) for x in xs]

    # mesh in the stair's own top landing
    if o["mesh_d"] and s["xyz"] > 2 * o["cover_side"]:
        out["mesh"] = (s["run_length"] + o["cover_side"],
                       s["run_length"] + s["xyz"] - o["cover_side"],
                       s["rise"] - ct - o["mesh_d"] / 2.0)
    return out



def bar_numbers(st):
    """The numbers layout() and min_waist() need, from the window's Stair
    settings (bar diameters taken as the model diameters, bends 4 x diameter)."""
    mb, ac, ms, cv, ft = st["mb"], st["ac"], st["ms"], st["cv"], st["ft"]
    dm = float(mb["type"][1:])
    dd = float(ac["type"][1:]) if ac["on"] else 0.0
    mesh = float(ms["type"][1:]) if ms["on"] else 0.0
    return {
        "cover_top": cv["ct"], "cover_soffit": cv["cs"], "cover_bottom": cv["cb"],
        "cover_side": cv["cside"], "corner_clear": cv["cc"], "cover_end": cv["ce"],
        "lap": mb["lap"], "main_d": dm, "main_dm": dm, "main_bend": 4 * dm,
        "hook_bend": 4 * dm, "dist_d": dd, "dist_dm": dd, "mesh_d": mesh,
        "dist_spacing": ac["sp"], "mesh_spacing": ms["sp"],
        "footing": (ft["w"], ft["d"]) if ft["on"] else None,
    }
