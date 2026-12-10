# -*- coding: utf-8 -*-
# "Precast Wall Rebar"
# "Seed43"
# """
# Reinforce precast concrete wall panels with native Revit rebar from a
# dialogue: pick a layout, set the mesh, the trim bars round openings, the
# edge bars, starter bars, joint ligatures and lifting insert stiffeners,
# then Apply to the panels you pick. Each panel is set out from its own size
# and openings. Bars made here are tagged, so an update replaces only them
# and leaves bars drawn by hand.
# """
import os.path as op

from Snippets import _userdata
from Snippets import _wall_window as ww

import precast_engine as engine
from precast_fields import FIELDS, LABELS

# ── CONSTANTS ───────────────────────────────────────────────────────────────

SCRIPT_DIR = op.dirname(__file__)
TITLE = u"Precast Wall Rebar"
SETTINGS = _userdata.user_path(u"Precast Wall Rebar", u"settings.json")

DEFAULTS = {"layout": engine.LAYOUTS[0][0], "wall_l": u"3000", "wall_h": u"2800", "wall_t": u"150",
            "op_on": True, "op_x": u"1000", "op_w": u"1000", "op_sill": u"900", "op_h": u"1200"}

CALCS = ("mesh", "trim", "starter", "lig", "lift")
DIA = {"mesh": None, "trim": "t_d", "starter": "s_d", "lig": "g_d", "lift": "k_d"}


# ── HELPERS (private to this file) ──────────────────────────────────────────

def plan_cover(window):
    """The edge cover typed in the panel (mm), for the drawing's dimension."""
    try:
        return float(window.edge_cover_tb.Text)
    except ValueError:
        return 25.0


# ── WINDOW ──────────────────────────────────────────────────────────────────

class PrecastWindow(ww.WallWindow):
    """The Precast Wall Rebar dialogue. Picks hide it; it comes back after."""

    XAML = op.join(SCRIPT_DIR, "PrecastWallRebar.xaml")
    FIELDS = FIELDS
    LABELS = LABELS
    ENGINE = engine
    SETTINGS = SETTINGS
    SCRIPT_DIR = SCRIPT_DIR
    BASE_DEFAULTS = DEFAULTS
    CANVASES = ("elev_canvas", "sec_canvas")
    CALC_NAMES = tuple("calc_{0}_tb".format(k) for k in CALCS + ("steel", "rate"))
    KEEP_ON_LAYOUT = ("wall_l", "wall_h", "op_on", "op_x", "op_w", "op_sill", "op_h")

    # --- checks ---
    def check(self, o):
        for key, name in (("wall_l", u"The panel's length"), ("wall_h", u"The panel's height"),
                          ("wall_t", u"The panel's thickness")):
            if o[key] <= 0:
                raise ValueError(u"{0} must be above 0.".format(name))
        if not any(o[k] for k in ("m_on", "t_on", "e_on", "s_on", "g_on", "k_on")):
            raise ValueError(u"Switch on at least one group of bars.")
        for pre, flag in (("mh", "m_on"), ("mv", "m_on"), ("t", "t_on"), ("e", "e_on"), ("s", "s_on"),
                          ("g", "g_on"), ("k", "k_on")):
            if o[flag] and o[pre + "_bar"] is None:
                raise ValueError(u"Choose a bar for each group that is on.")
        if o["face_cover"] < 0 or o["edge_cover"] < 0:
            raise ValueError(u"The cover cannot be below 0.")
        if o["m_on"] and (o["mh_sp"] <= 0 or o["mv_sp"] <= 0):
            raise ValueError(u"The mesh spacing must be above 0.")
        if o["s_on"] and o["s_sp"] <= 0 or o["g_on"] and o["g_sp"] <= 0:
            raise ValueError(u"The spacing must be above 0.")
        if o["op_on"]:
            if o["op_w"] <= 0 or o["op_h"] <= 0 or o["op_sill"] < 0:
                raise ValueError(u"The opening's size must be above 0.")
            if o["op_x"] < 0 or o["op_x"] + o["op_w"] > o["wall_l"] or o["op_sill"] + o["op_h"] > o["wall_h"]:
                raise ValueError(u"The opening does not fit in the panel.")

    def preview_extra(self, opts):
        L, H, T = opts["wall_l"], opts["wall_h"], opts["wall_t"]
        opens = []
        if opts["op_on"]:
            x0 = -L / 2.0 + opts["op_x"]
            opens.append((x0, x0 + opts["op_w"], opts["op_sill"], opts["op_sill"] + opts["op_h"]))
        return {"L": L, "H": H, "T": T, "openings": opens}


    def preview(self):
        opts, o, plan = ww.WallWindow.preview(self)
        if o["m_on"]:
            d1, d2 = o["mh_dm"], o["mv_dm"]
            need = (2 * (d1 + d2) if o["m_place"] == u"faces" else (d1 + d2)) + 2 * o["face_cover"] * (
                1 if o["m_place"] != u"centre" else 0)
            if need > o["T"]:
                raise ValueError(u"The mesh does not fit across the panel's thickness.")
        return opts, o, plan

    # --- the drawings' input boxes and callouts ---
    EDITORS = (("wall_l", "wall_l_tb", "elev_edit"), ("wall_h", "wall_h_tb", "elev_edit"),
               ("op_x", "op_x_tb", "elev_edit"), ("op_w", "op_w_tb", "elev_edit"),
               ("op_sill", "op_sill_tb", "elev_edit"), ("op_h", "op_h_tb", "elev_edit"),
               ("edge_cover", "edge_cover_tb", "elev_edit"), ("t_ext", "t_ext_tb", "elev_edit"),
               ("s_proj", "s_proj_tb", "elev_edit"), ("s_embed", "s_embed_tb", "elev_edit"),
               ("g_proj", "g_proj_tb", "elev_edit"), ("g_embed", "g_embed_tb", "elev_edit"),
               ("k_top", "k_top_tb", "elev_edit"), ("k_side", "k_side_tb", "elev_edit"),
               ("p_t", "wall_t_tb", "sec_edit"), ("face_cover", "face_cover_tb", "sec_edit"))

    STATIC = {"wall_l": u"Length", "wall_h": u"Height", "p_t": u"Thickness"}

    CALLOUTS = (
        ("c_mh", "elev_edit", (("bar", "mh_bar_cb"), ("w", u"@"), ("num", "mh_sp_tb"), ("w", u"HORIZ"))),
        ("c_mv", "elev_edit", (("bar", "mv_bar_cb"), ("w", u"@"), ("num", "mv_sp_tb"), ("w", u"VERT"))),
        ("c_trim", "elev_edit", (("bar", "t_bar_cb"), ("w", u"TRIM"))),
        ("c_edge", "elev_edit", (("bar", "e_bar_cb"), ("w", u"EDGE"))),
        ("c_start", "elev_edit", (("bar", "s_bar_cb"), ("w", u"@"), ("num", "s_sp_tb"), ("w", u"STARTERS"))),
        ("c_lig", "elev_edit", (("bar", "g_bar_cb"), ("w", u"@"), ("num", "g_sp_tb"), ("w", u"LIGATURES"))),
        ("c_lift", "elev_edit", (("bar", "k_bar_cb"), ("w", u"LIFTING"))))

    # --- drawings ---
    def draw(self, opts, o, plan):
        self._draw_elevation(plan)
        self._draw_plan(plan)

    @staticmethod
    def _mesh_ink(side):
        return ww.INK_MESH

    def _draw_elevation(self, plan):
        c = self.elev_canvas
        c.Children.Clear()
        ink = self.TryFindResource("BrushTextPrimary")
        L, H = plan["L"], plan["H"]
        k = min(440.0 / L, 290.0 / H)
        xa, yt = 150.0, 34.0
        xb, yb = xa + L * k, yt + H * k

        def X(x):
            return xa + (x + L / 2.0) * k

        def Y(z):
            return yb - z * k
        ww.rect(c, xa, yt, xb, yb)
        for x0, x1, z0, z1 in plan["openings"]:
            ww.rect(c, X(x0), Y(z1), X(x1), Y(z0), ww.OPENING)
        # the back layer first, so the front layer shows over it
        for m in sorted(plan["mesh"], key=lambda m: m["side"] != u"b"):
            ink_m = self._mesh_ink(m["side"])
            thick = max(1.6, min(m["dm"] * k, 2.0))
            for i in range(m["n"]):
                p = m["p0"] + (m["p1"] - m["p0"]) * i / float(max(m["n"] - 1, 1))
                if m["dir"] == u"h":
                    ww.bar_line(c, ink_m, X(m["a"]), Y(p), X(m["b"]), Y(p), thick)
                else:
                    ww.bar_line(c, ink_m, X(p), Y(m["a"]), X(p), Y(m["b"]), thick)
        for t in plan["trim"]:
            (xa_, za), (xb_, zb) = t["pts"]
            if t["kind"] == u"edge":      # the edging follows the bar direction
                ink_t = ww.INK_A if abs(zb - za) < abs(xb_ - xa_) else ww.INK_C
            else:                         # trimmers, diagonals, lifting stiffeners
                ink_t = ww.INK_B
            ww.bar_line(c, ink_t, X(xa_), Y(za), X(xb_), Y(zb), 3.0)
        for s in plan["starter"]:
            for i in range(s["n"]):
                x = s["x0"] + (s["x1"] - s["x0"]) * i / float(max(s["n"] - 1, 1))
                ww.bar_line(c, ww.INK_D, X(x), Y(s["z0"]), X(x), Y(s["z1"]), 3.2)
        for g in plan["ligature"]:
            xs = [p[0] for p in g["pts"]]
            xin, xout = (min(xs), max(xs)) if g["side"] == u"right" else (max(xs), min(xs))
            for i in range(g["n"]):
                z = g["z0"] + (g["z1"] - g["z0"]) * i / float(max(g["n"] - 1, 1))
                ww.bar_line(c, ww.INK_D, X(xin), Y(z), X(xout), Y(z), 3.2)
        for x, z in plan["insert"]:
            ww.dot(c, ww.OUTLINE, X(x), Y(z), 8)

        # --- dimensions: L under it, H on the left ---
        below = min(plan["starter"][0]["z0"] * -k, 36.0) if plan["starter"] else 0.0
        yd = yb + 40.0 + below
        for x in (xa, xb):
            ww.ext_line(c, ink, x, yb + 4.0, x, yd + 6.0)
        ww.dim_line(c, ink, xa, yd, xb, yd)
        self.place_editor("wall_l", (xa + xb) / 2.0, yd)
        xd = xa - 92.0
        for y in (yt, yb):
            ww.ext_line(c, ink, xa - 4.0, y, xd - 6.0, y)
        ww.dim_line(c, ink, xd, yt, xd, yb)
        self.place_editor("wall_h", xd, (yt + yb) / 2.0, -90.0)

        # --- the opening and its trim ---
        for x0, x1, z0, z1 in plan["openings"][:1]:
            oy0, oy1, ox0, ox1 = Y(z0), Y(z1), X(x0), X(x1)
            head = [t for t in plan["trim"] if t["kind"] == u"head"][:1]
            if head:
                (hx0, hz), (hx1, _hz) = head[0]["pts"]
                yh = Y(hz) - 12.0
                ww.dim_outside(c, ink, X(x1), yh, X(hx1), yh)
                self.place_editor("t_ext", X(x1) + 40.0, yh - 14.0)

        # --- the edge cover, the starters and the ligatures ---
        xm = xb - 60.0
        ww.dim_outside(c, ink, xm, yt, xm, yt + max(plan_cover(self) * k, 4.0))
        self.place_editor("edge_cover", xm + 28.0, yt - 14.0)
        if plan["starter"]:
            s0 = plan["starter"][0]
            xl = xa - 58.0
            for y in (Y(s0["z1"]), yb, Y(s0["z0"])):
                ww.ext_line(c, ink, xa - 4.0, y, xl - 6.0, y)
            ww.dim_line(c, ink, xl, Y(s0["z1"]), xl, yb)
            self.place_editor("s_embed", xl, (Y(s0["z1"]) + yb) / 2.0, -90.0)
            ww.dim_line(c, ink, xl, yb, xl, Y(s0["z0"]))
            self.place_editor("s_proj", xl, (yb + Y(s0["z0"])) / 2.0, -90.0)
        if plan["ligature"]:
            g = plan["ligature"][-1]
            s = 1 if g["side"] == u"right" else -1
            xs = [p[0] for p in g["pts"]]
            yg = Y(g["z1"]) + 12.0
            xe, xo = (max(xs), min(xs)) if s > 0 else (min(xs), max(xs))
            xedge = xb if s > 0 else xa
            ww.dim_outside(c, ink, xedge, yg, X(xe), yg)
            self.place_editor("g_proj", X(xe) + 30.0 * s, yg - 14.0)
            xin = X(max(xs) if s < 0 else min(xs))
            ww.dim_line(c, ink, xedge, yg + 22.0, xin, yg + 22.0)
            self.place_editor("g_embed", (xedge + xin) / 2.0, yg + 22.0)
        if plan["insert"]:
            ix, iz = plan["insert"][0]
            ww.dim_outside(c, ink, X(ix) + 14.0, yt, X(ix) + 14.0, Y(iz))
            self.place_editor("k_top", X(ix) + 44.0, (yt + Y(iz)) / 2.0)
            ww.dim_line(c, ink, xa, Y(iz) + 14.0, X(ix), Y(iz) + 14.0)
            self.place_editor("k_side", (xa + X(ix)) / 2.0, Y(iz) + 14.0)

        # --- callouts, on the right ---
        col, ey = 625.0, 30.0
        picks = []
        h = [m for m in plan["mesh"] if m["dir"] == u"h" and m["side"] != u"b"][:1]
        if h:
            m = h[0]
            picks.append(("c_mh", X(m["b"]) - 6.0, Y(max(m["p0"], m["p1"]))))
        v = [m for m in plan["mesh"] if m["dir"] == u"v" and m["side"] != u"b"][:1]
        if v:
            m = v[0]
            picks.append(("c_mv", X(max(m["p0"], m["p1"])), Y(m["a"] + (m["b"] - m["a"]) * 0.85)))
        tr = sorted([t for t in plan["trim"] if t["kind"] in (u"head", u"jamb", u"sill", u"diag")],
                    key=lambda t: -(t["pts"][0][0] + t["pts"][1][0]))[:1]
        if tr:
            (a, b) = tr[0]["pts"]
            picks.append(("c_trim", X((a[0] + b[0]) / 2.0), Y((a[1] + b[1]) / 2.0)))
        ed = sorted([t for t in plan["trim"] if t["kind"] == u"edge"],
                    key=lambda t: -(t["pts"][0][0] + t["pts"][1][0]))[:1]
        if ed:
            (a, b) = ed[0]["pts"]
            picks.append(("c_edge", X((a[0] + b[0]) / 2.0), Y((a[1] + b[1]) / 2.0)))
        if plan["starter"]:
            s0 = plan["starter"][-1]
            picks.append(("c_start", X(s0["x1"]), Y(s0["z0"] / 2.0)))
        if plan["ligature"]:
            g = plan["ligature"][-1]
            xs = [p[0] for p in g["pts"]]
            picks.append(("c_lig", X(max(xs) if g["side"] == u"right" else min(xs)), Y(g["z0"])))
        lf = [t for t in plan["trim"] if t["kind"] == u"lift"][:1]
        if lf:
            (a, b) = lf[0]["pts"]
            picks.append(("c_lift", X(b[0]), Y(b[1])))
        self.callout_elbows(c, [(k, a, b, False) for k, a, b in picks], col, ey, 52.0, 2.0, 0.0)

    def _draw_plan(self, plan):
        """A plan through the panel at mid height, cut to the panel's end and
        the opening's edge and enlarged: the vertical bars as dots, the
        horizontal bars as lines, starters, and the ligature loops."""
        c = self.sec_canvas
        c.Children.Clear()
        ink = self.TryFindResource("BrushTextPrimary")
        L, T = plan["L"], plan["T"]
        w0 = -L / 2.0
        windows = [(w0 - 100.0, w0 + 340.0)]
        if plan["openings"]:
            ox0 = plan["openings"][0][0]
            a = ox0 - 230.0
            if a < windows[0][1] + 40.0:
                windows = [(w0 - 100.0, ox0 + 140.0)]
            else:
                windows.append((a, ox0 + 140.0))
        cut = ww.PlanCut(c, windows, 70.0, 500.0, 56.0, 118.0)
        X, Y, k = cut.X, cut.Y, cut.k
        # the concrete only between the panel's ends, the joint beyond it left clear
        yt, yb = cut.Y(T / 2.0), cut.Y(-T / 2.0)
        for i, ((a, b), (p0, p1)) in enumerate(zip(cut.windows, cut.px)):
            lo = max(a, w0)
            cut.piece(p0 + (lo - a) * k, p1, yt, yb, i > 0, True)
        for x0, x1, _z0, _z1 in plan["openings"]:
            for (p0, p1) in cut.pieces(x0, x1):
                ww.rect(c, p0, yt, p1, yb, ww.OPENING)
        zmid = plan["H"] / 2.0
        face = None
        for m in plan["mesh"]:
            if not (min(m["p0"], m["p1"]) <= zmid <= max(m["p0"], m["p1"]) if m["dir"] == u"h"
                    else m["a"] <= zmid <= m["b"]):
                continue
            ink_m = self._mesh_ink(m["side"])
            if m["side"] == u"f" and face is None:
                face = m
            if m["dir"] == u"h":
                for p0, p1 in cut.pieces(m["a"], m["b"]):
                    ww.bar_line(c, ink_m, p0, Y(m["y"]), p1, Y(m["y"]), max(5.0, m["dm"] * k))
            else:
                for i in range(m["n"]):
                    p = m["p0"] + (m["p1"] - m["p0"]) * i / float(max(m["n"] - 1, 1))
                    if cut.inside(p):
                        ww.bar_dot(c, ink_m, X(p), Y(m["y"]), m["dm"] * k)
        for s in plan["starter"]:
            for i in range(s["n"]):
                x = s["x0"] + (s["x1"] - s["x0"]) * i / float(max(s["n"] - 1, 1))
                if cut.inside(x):
                    ww.bar_dot(c, ww.INK_D, X(x), Y(s["y"]), 9.0)
        seen = set()
        for g in plan["ligature"]:
            if g["side"] in seen:
                continue
            seen.add(g["side"])
            p = g["pts"]
            for i in range(3):
                xs = (p[i][0], p[i + 1][0])
                if cut.inside(xs[0]) and cut.inside(xs[1]):
                    ww.bar_line(c, ww.INK_D, X(xs[0]), Y(p[i][1]), X(xs[1]), Y(p[i + 1][1]), 3.0)
        xd = cut.px[0][0] + 100.0 * k - 8.0
        for y in (yt, yb):
            ww.ext_line(c, ink, xd - 26.0, y, xd, y)
        ww.dim_line(c, ink, xd - 22.0, yt, xd - 22.0, yb)
        self.place_editor("p_t", xd - 22.0, 118.0, -90.0)
        if face is not None:
            yf = Y(face["y"] + face["dm"] / 2.0)
            xm = X(w0 + 300.0)
            ww.dim_outside(c, ink, xm, yt, xm, yf)
            self.place_editor("face_cover", xm + 28.0, yt - 16.0)

    # --- calculations ---
    def calc(self, opts, o, plan):
        lengths = engine.bar_length(plan)
        steel = 0.0
        for key in CALCS:
            if key == "mesh":
                kg = sum(m["n"] * (m["b"] - m["a"]) / 1000.0 * 0.00617 * (o["mh_d"] if m["dir"] == u"h" else o["mv_d"]) ** 2
                         for m in plan["mesh"])
            elif key == "trim":
                kg = sum(engine._seg(*t["pts"]) / 1000.0 * 0.00617 * (o["t_d"] if t["kind"] != u"edge" else o["e_d"]) ** 2
                         for t in plan["trim"] if t["kind"] not in (u"lift",))
            elif key == "lift":
                kg = lengths["lift"] * 0.00617 * o["k_d"] ** 2
            else:
                kg = lengths[key] * 0.00617 * o[DIA[key]] ** 2
            steel += kg
            getattr(self, "calc_{0}_tb".format(key)).Text = (
                u"{0:.1f} m  {1:.0f} kg".format(lengths[key], kg) if lengths[key] > 0 else u"-")
        area = plan["L"] * plan["H"] / 1e6
        for op in plan["openings"]:
            area -= (op[1] - op[0]) * (op[3] - op[2]) / 1e6
        self.calc_steel_tb.Text = u"{0:.0f} kg".format(steel)
        vol = area * plan["T"] / 1000.0
        self.calc_rate_tb.Text = u"{0:.0f} kg/m3".format(steel / vol) if vol > 0 else u""


def _save_settings(data):
    ww.save_settings(SETTINGS, data)


def run_action(window, action):
    """Do what a button asked for (a pick, then the work). Returns True when
    the tool is done and its window should close. Used by this tool's own
    main() and by the Rebar43 window, which hosts the tool."""
    return ww.run_action(window, action, engine, TITLE, SETTINGS)


def main():
    window = PrecastWindow()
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
