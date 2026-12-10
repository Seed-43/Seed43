# -*- coding: utf-8 -*-
# "Block Wall Rebar"
# "Seed43"
# """
# Reinforce reinforced concrete masonry walls with native Revit rebar from a
# dialogue: pick a layout, set the vertical core bars, bond beam bars, lintel
# bars and corner bars, then Apply to the walls you pick. Each wall is set out
# from its own size, openings and joined walls. Bars made here are tagged, so
# an update replaces only them and leaves bars drawn by hand.
# """
import os.path as op

import clr
clr.AddReference("PresentationCore")
clr.AddReference("PresentationFramework")
clr.AddReference("WindowsBase")
from System.Windows import Point, Size, Thickness
from System.Windows.Controls import Border, Canvas, TextBlock
from System.Windows.Media import RotateTransform, PointCollection
from System.Windows.Shapes import Polygon

from Snippets import _userdata
from Snippets import _wall_window as ww

from Snippets._detail_svg import draw_detail
import block_engine as engine
from block_fields import FIELDS, LABELS

# ── CONSTANTS ───────────────────────────────────────────────────────────────

SCRIPT_DIR = op.dirname(__file__)
TITLE = u"Block Wall Rebar"
SETTINGS = _userdata.user_path(u"Block Wall Rebar", u"settings.json")

DEFAULTS = {"layout": engine.LAYOUTS[0][0], "wall_l": u"4000", "wall_h": u"2600", "wall_t": u"190",
            "join_l": u"free", "join_r": u"free",
            "op_on": True, "op_x": u"1400", "op_w": u"1200", "op_sill": u"900", "op_h": u"1200"}

CALCS = ("vert", "horiz", "lintel", "corner")
INK = {"vert": ww.INK_C, "horiz": ww.INK_A, "lintel": ww.INK_B, "corner": ww.INK_A}


COURSE_H = 200.0         # mm: the block course the lintel sits in


# ── HELPERS (private to this file) ──────────────────────────────────────────

def _beside_opening(plan, s, i):
    """Is bar `i` of vertical set `s` the one beside an opening (an edge bar)?"""
    for x0, x1, _z0, _z1 in plan["openings"]:
        if i == s["n"] - 1 and abs(s["x1"] - x0) < 1000.0 and s["x1"] <= x0 + 1e-6 and s["x0"] < x0:
            return True
        if i == 0 and s["x0"] >= x1 - 1e-6 and s["x0"] - x1 < 1000.0:
            return True
    return False


def X_inv(px, xa, k, L):
    """The wall's x (mm from its centre) at a drawn x."""
    return (px - xa) / k - L / 2.0


# ── WINDOW ──────────────────────────────────────────────────────────────────

def _joins(kind, T, sign_dx=0.0):
    """The joins the drawings show at one end for a choice of Free, Corner, Tee."""
    if kind == u"corner":
        return [(u"corner", 0.0, 1.0, T)]
    if kind == u"tee":
        return [(u"tee", 0.0, 1.0, T), (u"tee", 0.0, -1.0, T)]
    return []


class BlockWindow(ww.WallWindow):
    """The Block Wall Rebar dialogue. Picks hide it; it comes back after."""

    XAML = op.join(SCRIPT_DIR, "BlockWallRebar.xaml")
    FIELDS = FIELDS
    LABELS = LABELS
    ENGINE = engine
    SETTINGS = SETTINGS
    SCRIPT_DIR = SCRIPT_DIR
    BASE_DEFAULTS = DEFAULTS
    CANVASES = ("elev_canvas", "sec_canvas", "lint_canvas")
    CALC_NAMES = tuple("calc_{0}_tb".format(k) for k in CALCS + ("steel", "rate"))
    KEEP_ON_LAYOUT = ("wall_l", "wall_h", "wall_t", "join_l", "join_r", "op_on", "op_x", "op_w",
                      "op_sill", "op_h")

    # --- checks ---
    def check(self, o):
        for key, name in (("wall_l", u"The wall's length"), ("wall_h", u"The wall's height"),
                          ("wall_t", u"The wall's thickness")):
            if o[key] <= 0:
                raise ValueError(u"{0} must be above 0.".format(name))
        if not any(o[k] for k in ("v_on", "h_on", "l_on", "c_on")):
            raise ValueError(u"Switch on at least one group of bars.")
        for key in ("v_on", "h_on", "l_on"):
            if o[key] and o[key[0] + "_bar"] is None:
                raise ValueError(u"Choose a bar for each group that is on.")
        if o["v_on"] and o["v_sp"] <= 0:
            raise ValueError(u"The vertical spacing must be above 0.")
        if o["l_on"] and o["l_link"]:
            if o["lk_bar"] is None:
                raise ValueError(u"Choose a bar for the lintel links.")
            if o["lk_sp"] <= 0:
                raise ValueError(u"The link spacing must be above 0.")
        if o["v_on"] and o["e_on"]:
            if o["e_bar"] is None:
                raise ValueError(u"Choose a bar for the end links.")
            if o["e_sp"] <= 0 or o["e_gap"] <= 0:
                raise ValueError(u"The end link spacing and the second bar's distance must be above 0.")
        if o["h_on"] and o["h_every"] <= 0:
            raise ValueError(u"The bond beam spacing must be above 0.")
        if o["op_on"]:
            if o["op_w"] <= 0 or o["op_h"] <= 0 or o["op_sill"] < 0:
                raise ValueError(u"The opening's size must be above 0.")
            if o["op_x"] < 0 or o["op_x"] + o["op_w"] > o["wall_l"] or o["op_sill"] + o["op_h"] > o["wall_h"]:
                raise ValueError(u"The opening does not fit in the wall.")

    def preview_extra(self, opts):
        L, H, T = opts["wall_l"], opts["wall_h"], opts["wall_t"]
        opens = []
        if opts["op_on"]:
            x0 = -L / 2.0 + opts["op_x"]
            opens.append((x0, x0 + opts["op_w"], opts["op_sill"], opts["op_sill"] + opts["op_h"]))
        return {"L": L, "H": H, "T": T, "openings": opens,
                "joins": {0: _joins(opts["join_l"], T), 1: _joins(opts["join_r"], T)}}

    # --- the drawings' input boxes and callouts ---
    EDITORS = (("wall_l", "wall_l_tb", "elev_edit"), ("wall_h", "wall_h_tb", "elev_edit"),
               ("op_x", "op_x_tb", "elev_edit"), ("op_w", "op_w_tb", "elev_edit"),
               ("op_sill", "op_sill_tb", "elev_edit"), ("op_h", "op_h_tb", "elev_edit"),
               ("v_top", "v_top_tb", "elev_edit"), ("v_below", "v_below_tb", "elev_edit"),
               ("l_bearing", "l_bearing_tb", "elev_edit"),
               ("p_t", "wall_t_tb", "sec_edit"), ("v_end", "v_end_tb", "sec_edit"),
               ("jamb_off", "jamb_off_tb", "sec_edit"), ("h_end", "h_end_tb", "sec_edit"),
               ("e_gap", "e_gap_tb", "sec_edit"),
               ("l_head", "l_head_tb", "lint_edit"), ("l_gap", "l_gap_tb", "lint_edit"),
               ("v_head", "v_head_tb", "lint_edit"))

    STATIC = {"wall_l": u"Length", "wall_h": u"Height", "p_t": u"Thickness"}

    CALLOUTS = (
        ("c_vert", "elev_edit", (("bar", "v_bar_cb"), ("w", u"VERT BARS @"), ("num", "v_sp_tb"), ("w", u"CRS"))),
        ("c_edge", "elev_edit", (("bar", "v_bar_cb"), ("w", u"VERTICAL EDGE BARS"))),
        ("c_horiz", "elev_edit", (("bar", "h_bar_cb"), ("w", u"HORIZ BARS @"), ("num", "h_every_tb"),
                                  ("w", u"CRS"))),
        ("c_top", "elev_edit", (("bar", "h_bar_cb"), ("w", u"TOP BOND BEAM BARS"))),
        ("c_lintel", "elev_edit", (("bar", "l_bar_cb"), ("w", u"HORIZONTAL BARS"))),
        ("c_lintelk", "elev_edit", (("bar", "l_bar_cb"), ("w", u"HORIZONTAL BARS"), ("br",),
                                    ("bar", "lk_bar_cb"), ("w", u"LINKS @"), ("num", "lk_sp_tb"), ("w", u"CRS"))),
        ("c_endlk", "elev_edit", (("bar", "e_bar_cb"), ("w", u"END LINKS @"), ("num", "e_sp_tb"), ("w", u"CRS"))),
        ("c_corner", "elev_edit", (("num", "c_leg_tb"), ("w", u"mm L-BARS"))))

    # --- drawings ---
    def draw(self, opts, o, plan):
        self._opts, self._o = opts, o
        values = dict(opts)
        values["l_count"] = unicode(int(o["l_count"]))
        for canvas, name in ((self.elev_canvas, "elevation.svg"), (self.sec_canvas, "plan.svg")):
            canvas.Children.Clear()
            draw_detail(self, canvas, op.join(SCRIPT_DIR, "details", name), values)
        self._draw_lintel(plan)

    def _draw_coded(self, plan):
        """The earlier way: the elevation and plan drawn from the layout (kept for reference)."""
        self._draw_elevation(plan)
        self._draw_plan(plan)

    def _draw_elevation(self, plan):
        c = self.elev_canvas
        c.Children.Clear()
        ink = self.TryFindResource("BrushTextPrimary")
        L, H = plan["L"], plan["H"]
        k = min(500.0 / L, 300.0 / H)
        xa, yt = 90.0, 34.0
        xb, yb = xa + L * k, yt + H * k

        def X(x):
            return xa + (x + L / 2.0) * k

        def Y(z):
            return yb - z * k
        ww.rect(c, xa, yt, xb, yb)
        for x0, x1, z0, z1 in plan["openings"]:
            ww.rect(c, X(x0), Y(z1), X(x1), Y(z0), ww.OPENING)
        edge_xs, all_xs = [], []
        for s in plan["vert"]:
            for i in range(s["n"]):
                x = s["x0"] + (s["x1"] - s["x0"]) * i / float(max(s["n"] - 1, 1))
                edge = _beside_opening(plan, s, i)
                if not s.get("over"):
                    all_xs.append((x, edge))
                if edge:
                    edge_xs.append(x)
                ww.bar_line(c, ww.INK_B if edge else INK["vert"], X(x), Y(s["z0"]), X(x), Y(s["z1"]),
                            max(2.6, s["dm"] * k * 1.5))
        for key in ("horiz", "lintel"):
            for b in plan[key]:
                ww.bar_line(c, INK[key], X(b["xa"]), Y(b["z"]), X(b["xb"]), Y(b["z"]), max(2.6, b["dm"] * k * 1.8))
        for b in plan["corner"]:
            p = b["pts"]
            ww.bar_line(c, INK["corner"], X(p[0][0]), Y(b["z"]), X(p[1][0]), Y(b["z"]), 3.0)
            ww.bar_dot(c, INK["corner"], X(p[1][0]), Y(b["z"]), 7.0)

        # --- dimensions: L under it, H on the left ---
        below = min(plan["vert"][0]["z0"] * -k, 36.0) if plan["vert"] and plan["vert"][0]["z0"] < 0 else 0.0
        yd = yb + 30.0 + below
        for x in (xa, xb):
            ww.ext_line(c, ink, x, yb + 4.0, x, yd + 6.0)
        ww.dim_line(c, ink, xa, yd, xb, yd)
        self.place_editor("wall_l", (xa + xb) / 2.0, yd)
        xd = xa - 34.0
        for y in (yt, yb):
            ww.ext_line(c, ink, xa - 4.0, y, xd - 6.0, y)
        ww.dim_line(c, ink, xd, yt, xd, yb)
        self.place_editor("wall_h", xd, (yt + yb) / 2.0, -90.0)

        # --- links over the lintel (optional), white ---
        for lk in plan["link"]:
            for i in range(lk["n"]):
                xl = X(lk["xa"] + (lk["xb"] - lk["xa"]) * i / float(max(lk["n"] - 1, 1)))
                ww.bar_line(c, ww.INK_LINK, xl, Y(lk["z1"]), xl, Y(lk["z0"]), 1.4)

        # --- the end links, edge on (flat loops round the two end bars) ---
        for lk in plan["endlink"]:
            for i in range(lk["n"]):
                zl = lk["z0"] + (lk["z1"] - lk["z0"]) * i / float(max(lk["n"] - 1, 1))
                xo, xi = sorted((lk["xo"], lk["xi"]))
                ww.bar_line(c, ww.INK_LINK, X(xo) - 3.0, Y(zl), X(xi) + 3.0, Y(zl), 1.4)

        # --- covers along the bars: the stop below the top, the lap below the base ---
        if plan["vert"]:
            s0 = plan["vert"][0]
            xm = X(s0["x0"])
            ww.dim_outside(c, ink, xm + 12.0, yt, xm + 12.0, Y(s0["z1"]))
            self.place_editor("v_top", xm + 40.0, yt - 14.0)
            if plan["openings"]:        # and again at the bar beside the opening
                before = [x for x in plan["vert"] if x["x1"] <= plan["openings"][0][0]]
                if before:
                    xj = X(before[-1]["x1"])
                    ww.dim_outside(c, ink, xj - 12.0, yt, xj - 12.0, Y(s0["z1"]))
            if s0["z0"] < 0:
                ww.dim_outside(c, ink, xm + 12.0, yb, xm + 12.0, Y(s0["z0"]))
                self.place_editor("v_below", xm + 40.0, Y(s0["z0"]) + 14.0)
        if plan["lintel"] and plan["openings"]:
            b = [x for x in plan["lintel"] if x["kind"] == u"lintel"][:1]
            if b:
                b = b[0]
                yl = Y(b["z"]) + 64.0
                xl0, xl1 = X(b["xa"]), X(plan["openings"][0][0])
                ww.ext_line(c, ink, xl0, Y(b["z"]) + 4.0, xl0, yl + 8.0)
                ww.dim_line(c, ink, xl0, yl, xl1, yl)
                self.place_editor("l_bearing", (xl0 + xl1) / 2.0, yl - 27.0)

        # --- callouts, on the right ---
        col, ey = 620.0, 40.0
        picks = []
        spans = []                                  # spacing lines drawn after the callouts
        if all_xs:
            normal = [x for x, e in all_xs if not e]
            y_v = Y(H * 0.08)
            if normal:
                picks.append(("c_vert", X(normal[0]), y_v, True))
                spans.append((y_v, [X(x) for x in normal]))
            if edge_xs:
                y_e = Y(H * 0.3)
                picks.append(("c_edge", X(edge_xs[0]), y_e, True))
                spans.append((y_e, [X(x) for x in edge_xs]))
        ring_x = None
        if plan["horiz"]:
            mid = [b for b in plan["horiz"] if b["z"] < H - 400.0] or plan["horiz"]
            b = mid[-1]
            ring_x = X(b["xb"]) - 30.0
            right_links = [lk for lk in plan["endlink"] if lk["xi"] < lk["xo"]]
            if right_links:                         # clear of the end links' ladder
                ring_x = min(ring_x, X(right_links[0]["xi"]) - 24.0)
            top_b = max(plan["horiz"], key=lambda q: q["z"])
            if len({q["z"] for q in plan["horiz"]}) > 1 and b["z"] < top_b["z"]:
                # the top course its own callout, the beams below share theirs
                picks.append(("c_top", ring_x, Y(top_b["z"]), False))
                picks.append(("c_horiz", ring_x, Y(b["z"]), False))
            else:
                picks.append(("c_horiz", ring_x, Y(top_b["z"]), False))
        if plan["lintel"]:
            b = plan["lintel"][0]
            picks.append(("c_lintelk" if plan["link"] else "c_lintel", X(b["xb"]) - 40.0,
                          Y(b["z"] + (60.0 if plan["link"] else 0.0)), False))
        if plan["endlink"]:
            lk = max(plan["endlink"], key=lambda q: q["xo"])     # the one nearest the callouts
            picks.append(("c_endlk", X((lk["xo"] + lk["xi"]) / 2.0), Y(lk["z0"] + (lk["z1"] - lk["z0"]) * 0.45),
                          True))
        if plan["corner"]:
            b = plan["corner"][0]
            picks.append(("c_corner", X(b["pts"][1][0]), Y(b["z"]), True))
        self.callout_elbows(c, picks, col, ey, 56.0, 2.0)
        # --- spacing lines: arrows on the end bars, rings on the bars between ---
        for y, xs in spans:
            for j, xp in enumerate(xs):
                if j == 0:
                    continue
                if j == len(xs) - 1 and len(xs) > 1:
                    ww.arrow(c, ink, xp, y, 1.0 if y == spans[0][0] else -1.0, 0.0, 9.0, 3.2)
                else:
                    ww.ring(c, ink, xp, y)
        if ring_x is not None:
            zs = sorted({b["z"] for b in plan["horiz"] if b["xa"] <= X_inv(ring_x, xa, k, L) <= b["xb"]},
                        reverse=True)
            if len(zs) > 1:
                ww.line(c, ink, ring_x, Y(zs[0]), ring_x, Y(zs[-1]), 1.0)
                ww.arrow(c, ink, ring_x, Y(zs[-1]), 0.0, 1.0, 9.0, 3.2)
                for z in zs[1:-1]:
                    ww.ring(c, ink, ring_x, Y(z))

    def _draw_plan(self, plan):
        """A plan through a bond beam, cut to the wall's end and the opening's
        edge and enlarged: the vertical bars as dots, the bond bars as lines
        and the corner bars."""
        c = self.sec_canvas
        c.Children.Clear()
        ink = self.TryFindResource("BrushTextPrimary")
        L, T = plan["L"], plan["T"]
        w0 = -L / 2.0
        reach = 340.0
        left_links = [lk for lk in plan["endlink"] if lk["xi"] > lk["xo"]]
        if left_links:                                                       # room for the end link
            reach = max(reach, left_links[0]["xi"] - w0 + 120.0)
        windows = [(w0, w0 + reach)]
        if plan["openings"]:
            ox0 = plan["openings"][0][0]
            a = ox0 - 230.0
            if a < windows[0][1] + 40.0:
                windows = [(w0, ox0 + 140.0)]
            else:
                windows.append((a, ox0 + 140.0))
        windows = [(a, min(b, L / 2.0)) for a, b in windows]
        cut = ww.PlanCut(c, windows, 60.0, 520.0, 56.0, 118.0)
        X, Y, k = cut.X, cut.Y, cut.k
        yt, yb = cut.body(T)
        for x0, x1, _z0, _z1 in plan["openings"]:
            for (p0, p1) in cut.pieces(x0, x1):
                ww.rect(c, p0, yt, p1, yb, ww.OPENING)
        # the plan is cut through one bond beam: one that runs past the opening's
        # height (broken at it) when there is an opening, else the lowest
        zs = sorted({b["z"] for b in plan["horiz"]})
        zc = zs[0] if zs else None
        if plan["openings"] and zs:
            ozs = [z for z in zs if plan["openings"][0][2] <= z <= plan["openings"][0][3]]
            zc = ozs[0] if ozs else zs[0]
        beams = {}
        for b in plan["horiz"]:
            if b["z"] == zc:
                beams.setdefault((round(b["xa"]), round(b["xb"])), b)
        hb = 0.0                                    # drawn width of a bond bar in the middle of the core
        for b in beams.values():
            if any(abs(y) < 1.0 for y in b["ys"]):
                hb = max(hb, max(5.0, b["dm"] * k))
        for b in beams.values():
            for y in b["ys"]:
                for p0, p1 in cut.pieces(b["xa"], b["xb"]):
                    ww.bar_line(c, INK["horiz"], p0, Y(y), p1, Y(y), max(5.0, b["dm"] * k))
        done = set()
        for b in plan["corner"]:
            key = tuple(b["pts"])
            if key in done:
                continue
            done.add(key)
            p = b["pts"]
            for p0, p1 in cut.pieces(min(p[0][0], p[1][0]), max(p[0][0], p[1][0])):
                ww.bar_line(c, INK["corner"], p0, Y(p[0][1]), p1, Y(p[1][1]), 3.0)
            if cut.inside(p[1][0]):
                ww.bar_line(c, INK["corner"], X(p[1][0]), Y(p[1][1]), X(p[1][0]) + (p[2][0] - p[1][0]) * k,
                            Y(p[1][1]) - (p[2][1] - p[1][1]) * k, 3.0)
        def y_dot(s):                               # beside the bond bar, touching it, not through it
            return Y(0) - ((hb + s["dm"] * k) / 2.0 if hb else 0.0)
        cut_z = zc if zc is not None else plan["H"] / 2.0
        for s in plan["vert"]:
            if not s["z0"] <= cut_z <= s["z1"]:                 # over or under an opening: not on this plan
                continue
            for i in range(s["n"]):
                x = s["x0"] + (s["x1"] - s["x0"]) * i / float(max(s["n"] - 1, 1))
                if cut.inside(x):
                    ww.bar_dot(c, ww.INK_B if _beside_opening(plan, s, i) else INK["vert"], X(x), y_dot(s),
                               s["dm"] * k)

        # --- the end link (white) round the end bar and the one near it ---
        s0 = plan["vert"][0] if plan["vert"] else None
        if left_links and s0:
            xs2 = [left_links[0]["xo"], left_links[0]["xi"]]
            if cut.inside(xs2[0]) and cut.inside(xs2[1]):
                # round ends round each bar, open in the middle of one side
                r = 15.0
                xl, xr = X(xs2[0]) - r + 4.0, X(xs2[1]) + r - 4.0
                yT, yB = y_dot(s0) - r, y_dot(s0) + r
                gap = (xr - xl) * 0.18
                xm = (xl + xr) / 2.0
                ww.bar_path(c, ww.INK_LINK, [(xm - gap, yT), (xl, yT), (xl, yB), (xr, yB), (xr, yT), (xm + gap, yT)],
                            3.0, r)
                for xb_ in xs2:                         # the bars over the link
                    ww.bar_dot(c, INK["vert"], X(xb_), y_dot(s0), s0["dm"] * k)

        # --- dimensions: the thickness, the first bar, the bar beside an opening, the bond stop ---
        xd = cut.px[0][0] - 28.0
        for y in (yt, yb):
            ww.ext_line(c, ink, xd - 6.0, y, cut.px[0][0] - 4.0, y)
        ww.dim_line(c, ink, xd, yt, xd, yb)
        self.place_editor("p_t", xd, 118.0, -90.0)
        yu = yt - 22.0
        if plan["vert"]:
            s0 = plan["vert"][0]
            xa = cut.px[0][0]
            ww.ext_line(c, ink, xa, yt - 3.0, xa, yu - 6.0)
            ww.ext_line(c, ink, X(s0["x0"]), yt - 3.0, X(s0["x0"]), yu - 6.0)
            ww.dim_outside(c, ink, xa, yu, X(s0["x0"]), yu)
            self.place_editor("v_end", xa + 30.0, yu - 18.0)
            if left_links and cut.inside(left_links[0]["xi"]):
                x2 = left_links[0]["xi"]
                ww.ext_line(c, ink, X(x2), yt - 3.0, X(x2), yu - 6.0)
                ww.dim_line(c, ink, X(s0["x0"]), yu, X(x2), yu)
                self.place_editor("e_gap", (X(s0["x0"]) + X(x2)) / 2.0, yu - 18.0)
            if plan["openings"]:
                ox0 = plan["openings"][0][0]
                xj = X(ox0 - self._jamb(plan))
                ww.ext_line(c, ink, xj, yt - 3.0, xj, yu - 6.0)
                ww.ext_line(c, ink, X(ox0), yt - 3.0, X(ox0), yu - 6.0)
                ww.dim_outside(c, ink, xj, yu, X(ox0), yu)
                self.place_editor("jamb_off", X(ox0) + 8.0, yu - 18.0)
        self._draw_lintel(plan)
        if plan["horiz"]:
            b = plan["horiz"][0]
            if b["xa"] > -L / 2.0 + 1.0 and cut.inside(b["xa"]):
                yl = yb + 24.0
                xa = cut.px[0][0]
                ww.ext_line(c, ink, xa, yb + 3.0, xa, yl + 6.0)
                ww.ext_line(c, ink, X(b["xa"]), yb + 3.0, X(b["xa"]), yl + 6.0)
                ww.dim_outside(c, ink, xa, yl, X(b["xa"]), yl)
                self.place_editor("h_end", xa + 30.0, yl + 16.0)

    def _tag(self, canvas, text, cx, cy, angle=0.0):
        """A figure on a plain tag (a dimension that is shown, not edited)."""
        tag = Border()
        tag.Background = self.TryFindResource("BrushCardBg")
        tag.Padding = Thickness(3, 1, 3, 1)
        tb = TextBlock()
        tb.FontSize = 12
        tb.Foreground = self.TryFindResource("BrushTextPrimary")
        tb.Text = text
        tag.Child = tb
        tag.Measure(Size(200.0, 40.0))
        Canvas.SetLeft(tag, cx - tag.DesiredSize.Width / 2.0)
        Canvas.SetTop(tag, cy - tag.DesiredSize.Height / 2.0)
        tag.RenderTransformOrigin = Point(0.5, 0.5)
        tag.RenderTransform = RotateTransform(angle)
        canvas.Children.Add(tag)

    def _draw_lintel(self, plan):
        """The lintel section: a detail SVG with the tool's boxes on it."""
        c = self.lint_canvas
        c.Children.Clear()
        if not plan["openings"]:
            return
        opts = dict(self._opts)
        opts["l_count"] = unicode(int(self._o["l_count"]))
        draw_detail(self, c, op.join(SCRIPT_DIR, "details", "lintel.svg"), opts, 1.0, 0.0, 0.0)

    def _draw_lintel_drawn(self, plan):
        """The lintel in section, in its own panel: the lintel course over the
        opening, cut top and bottom with slanted break lines, the bars end on
        (one alone, or a pair in a link round both) and the core bar through it."""
        c = self.lint_canvas
        c.Children.Clear()
        ink = self.TryFindResource("BrushTextPrimary")
        lin = [b for b in plan["lintel"] if b["kind"] == u"lintel"]
        if not lin or not plan["openings"]:
            return
        first = lin[0]
        group = sorted([b for b in lin if abs(b["xa"] - first["xa"]) < 1.0], key=lambda b: -b["z"])
        T = plan["T"]
        zh = plan["openings"][0][3]
        k = 0.55
        x0, y0 = 40.0, 22.0
        zt, zb = 300.0, -70.0
        sl = 7.0                                            # the slant of the break lines

        def Y(z):
            return y0 + (zt - z) * k
        xe = x0 + T * k
        xm = (x0 + xe) / 2.0

        def poly(pts, fill):
            g = Polygon()
            g.Points = PointCollection([Point(px, py) for px, py in pts])
            g.Fill = fill
            g.Stroke = ww.OUTLINE
            g.StrokeThickness = 1.2
            c.Children.Add(g)

        def at(x, y_level):                                 # a point on a slanted cut line
            return (x, y_level - (x - x0) / (xe - x0) * sl)
        top_l, top_r = at(x0, Y(zt)), at(xe, Y(zt))
        bot_l, bot_r = at(x0, Y(zb)), at(xe, Y(zb))
        poly([top_l, top_r, (xe, Y(0.0)), (x0, Y(0.0))], ww.CONCRETE)          # the lintel course
        poly([(x0, Y(0.0)), (xe, Y(0.0)), bot_r, bot_l], ww.OPENING)            # the opening under it
        for (xa_, ya_), (xb_, yb_) in ((top_l, top_r), (bot_l, bot_r)):
            dx, dy = (xb_ - xa_) * 0.06, (yb_ - ya_) * 0.06
            ww.line(c, ww.INK_LINK, xa_ - dx, ya_ - dy, xb_ + dx, yb_ + dy, 1.6)
        # the core bar, down the middle
        links = plan["link"][:1]
        d = max(first["dm"] * k, 8.0)
        cw = 3.0                                            # drawn width of the core bar
        xc, xg = xm - d / 2.0, xm + cw / 2.0                # core bar and lintel bars side by side, touching
        # the vertical bar over the opening, when there is one: from v_head above the head
        over = [v for v in plan["vert"] if v.get("over") and v["z0"] > zh - 1.0]
        if over:
            zv = over[0]["z0"] - zh
            ww.bar_line(c, INK["horiz"], xc, at(xc, Y(zt))[1] + 2.0, xc, Y(zv), cw)
            xdl = x0 - 18.0                                 # its stop, dimensioned on the left
            for z in (zv, 0.0):
                ww.ext_line(c, ink, xc - 4.0 if z else x0 - 4.0, Y(z), xdl - 6.0, Y(z))
            ww.dim_outside(c, ink, xdl, Y(zv), xdl, Y(0.0))
            self.place_editor("v_head", xdl - 4.0, Y(zv) - 22.0, -90.0)
        if links:
            lk = links[0]
            w = T * k * 0.34                                # drawn width of the link
            r = w / 2.0
            za, zb2 = lk["z0"] - zh, lk["z1"] - zh
            xl, xr = xm - r, xm + r                        # round the core bar and the lintel bars
            hk = max(lk["h"] * k, r * 1.6)
            # a long leg on one side, round ends over the bars, short return legs
            ww.bar_path(c, ww.INK_LINK, [(xr, Y(zb2) + hk), (xr, Y(zb2)), (xl, Y(zb2)), (xl, Y(za)),
                                         (xr, Y(za)), (xr, Y(za) - hk)], 2.6, r)
        for g in group:
            ww.bar_dot(c, INK["vert"], xg, Y(g["z"] - zh), d)
        # dimensions on the right: between the bars, then the lowest bar to the opening's head
        xd = xe + 22.0
        marks = [g["z"] - zh for g in group] + [0.0]
        for za_, zb_ in zip(marks, marks[1:]):
            for z in (za_, zb_):
                ww.ext_line(c, ink, xe + 4.0, Y(z), xd + 6.0, Y(z))
            if za_ - zb_ >= 80.0:
                ww.dim_line(c, ink, xd, Y(za_), xd, Y(zb_))
            else:
                ww.dim_outside(c, ink, xd, Y(za_), xd, Y(zb_))
        if len(group) > 1:
            self.place_editor("l_gap", xd + 13.0, (Y(marks[0]) + Y(marks[1])) / 2.0, -90.0)
        self.place_editor("l_head", xd + 13.0, (Y(marks[-2]) + Y(0.0)) / 2.0 + (12.0 if marks[-2] < 80 else 0.0),
                          -90.0)

    @staticmethod
    def _jamb(plan):
        """The distance from the opening's edge to the bar beside it, read
        back from the drawn zones."""
        if plan["openings"] and plan["vert"]:
            x0 = plan["openings"][0][0]
            before = [s["x1"] for s in plan["vert"] if s["x1"] <= x0]
            if before:
                return x0 - max(before)
        return 100.0

    # --- calculations ---
    def calc(self, opts, o, plan):
        lengths = engine.bar_length(plan)
        dia = {"vert": o["v_d"], "horiz": o["h_d"], "lintel": o["l_d"], "corner": o["h_d"]}
        steel = 0.0
        for key in CALCS:
            kg = lengths[key] * 0.00617 * dia[key] ** 2
            if key == "lintel":         # the links count with the lintel bars, at their own size
                kg += lengths["link"] * 0.00617 * o.get("lk_d", 0.0) ** 2
            if key == "vert":           # and the end links with the vertical bars
                kg += lengths["endlink"] * 0.00617 * o.get("e_d", 0.0) ** 2
            steel += kg
            getattr(self, "calc_{0}_tb".format(key)).Text = (
                u"{0:.1f} m  {1:.0f} kg".format(lengths[key], kg) if lengths[key] > 0 else u"-")
        area = plan["L"] * plan["H"] / 1e6
        for op in plan["openings"]:
            area -= (op[1] - op[0]) * (op[3] - op[2]) / 1e6
        self.calc_steel_tb.Text = u"{0:.0f} kg".format(steel)
        self.calc_rate_tb.Text = u"{0:.1f} kg/m2".format(steel / area) if area > 0 else u""


def _save_settings(data):
    ww.save_settings(SETTINGS, data)


def run_action(window, action):
    """Do what a button asked for (a pick, then the work). Returns True when
    the tool is done and its window should close. Used by this tool's own
    main() and by the Rebar43 window, which hosts the tool."""
    return ww.run_action(window, action, engine, TITLE, SETTINGS)


def main():
    window = BlockWindow()
    while True:
        window.action = None
        window.ShowDialog()
        action = window.action
        if action is None:
            break
        if run_action(window, action):
            break
    _save_settings(window.settings())


if __name__ == "__main__":
    main()
