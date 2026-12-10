# -*- coding: utf-8 -*-
"""The settings of the all-hosts reinforcement window, and the calculations
behind them: what each host (pad, column, wall, beam, slab) asks for, the
defaults, the linked covers, bar counts and positions, areas, tie spacing.

Pure Python (no Revit, no WPF), so it runs in plain CPython for tests. The
drawing code (_rebar_draw.py) and the window (Reinforcement tool) both read
from here. Values are saved as JSON: {host: {section: {key: value}}}.
"""
from __future__ import division

import copy
import json
import math

from Snippets import _stair_calc as sc

__all__ = ["BAR_AREA", "HOSTS", "SPEC", "COVKEYS", "defaults", "all_defaults", "sync_covers",
           "sync_lap", "expo_covers", "dep", "is_bad", "pos", "count", "area", "dia",
           "ez_cfg", "tie_positions", "MARK_OPTS", "TARGET_MODES", "DROSSBACH", "DROSSBACH_OPTS", "duct_outside", "NIB_TABLES", "nib_effective", "nib_row", "STAIR_LEVELS", "stair_values", "stair_info", "output_value", "centre_pos", "wall_layers", "wall_cover_text", "CTX", "WALL_OUTER", "validate", "payload", "merge_settings"]

# ── CONSTANTS ───────────────────────────────────────────────────────────────

BAR_AREA = {u"Ø8": 50.3, u"Ø10": 78.5, u"Ø12": 113.0, u"Ø16": 201.0, u"Ø20": 314.0, u"Ø25": 491.0}
TYPES = [u"Ø8", u"Ø10", u"Ø12", u"Ø16", u"Ø20", u"Ø25"]
HOSTS = [u"Pad", u"Column", u"Wall", u"Block", u"Nib", u"Beam", u"Slab", u"Stair", u"All"]
# the names the window shows (the settings keep the keys)
HOST_LABEL = {u"Wall": u"PC Wall", u"Block": u"Block Wall", u"Nib": u"Nib / In-situ Wall", u"All": u"All hosts"}

# (host, geometry key, covers key, label): the covers that "All hosts" fills
COVKEYS = [("Pad", "cb", "Pad_b", u"Bottom"), ("Pad", "ct", "Pad_t", u"Top"), ("Pad", "cs", "Pad_s", u"Sides"),
           ("Column", "cs", "Col_s", u"Sides (ties)"), ("Column", "ce", "Col_e", u"Ends"),
           ("Wall", "cf1", "Wall_f1", u"Face 1"), ("Wall", "cf2", "Wall_f2", u"Face 2"),
           ("Wall", "ce", "Wall_e", u"Ends and top"),
           ("Beam", "ct", "Beam_t", u"Top"), ("Beam", "cb", "Beam_b", u"Bottom"),
           ("Beam", "cs", "Beam_s", u"Sides"), ("Beam", "ce", "Beam_e", u"Ends"),
           ("Slab", "ct", "Slab_t", u"Top"), ("Slab", "cb", "Slab_b", u"Bottom"),
           ("Slab", "ce", "Slab_e", u"Edges")]

EXPOSURES = [u"Internal, dry", u"Internal, damp", u"External", u"In ground"]


# ── FIELD BUILDERS ──────────────────────────────────────────────────────────

def _f(t, k, l, d, **kw):
    f = {"k": k, "l": l, "t": t, "d": d}
    f.update(kw)
    return f


def N(k, l, d, u=u"", mn=None, mx=None, **kw):
    return _f("n", k, l, d, u=u, min=mn, max=mx, **kw)


def S(k, l, opts, d=None, **kw):
    return _f("s", k, l, d if d is not None else opts[0], o=opts, **kw)


def K(k, l, d, **kw):
    return _f("k", k, l, d, **kw)


def C(k, l, d=u"#c0392b"):
    return _f("c", k, l, d)


def H(l):
    return {"g": l}


def O(k, l, fn, u=u""):
    return {"k": k, "l": l, "t": "o", "f": fn, "u": u, "d": None}


def T(k, l, d=u"0"):
    return _f("t", k, l, d, u=u"")


def _opt(s):
    return s.split("|")


# ── CALCULATIONS ────────────────────────────────────────────────────────────

def area(v):
    return BAR_AREA.get(v.get("type"), 0.0)


def dia(v):
    try:
        return float(unicode_(v.get("type", u""))[1:])
    except ValueError:
        return 0.0


def unicode_(s):
    try:
        return unicode(s)                   # IronPython 2
    except NameError:
        return str(s)


def pos(length, o1, o2, v):
    """Bar positions along a length: from o1 in to o2 from the far end, by
    spacing or by quantity (a list of distances from the start)."""
    span = length - o1 - o2
    if span < 0:
        return []
    if v.get("mode") == u"Quantity":
        n = max(2, int(v.get("qty", 2)))
    else:
        n = int(math.floor(span / max(25.0, float(v.get("sp", 200))))) + 1
    out = []
    for i in range(n):
        out.append(o1 + (0 if n == 1 else span * i / float(n - 1)))
    return out


def centre_pos(lo, hi, spacing):
    """Bar positions between lo and hi worked from the middle outward: a bar on the centre line and the same
    number each way, spaced evenly (never wider than `spacing`), the last ones on lo and hi."""
    spacing = max(25.0, float(spacing))
    if hi - lo <= 1e-6:
        return [(lo + hi) / 2.0]
    mid, half = (lo + hi) / 2.0, (hi - lo) / 2.0
    m = int(math.ceil(half / spacing - 1e-6))
    step = half / m
    return [mid + k * step for k in range(-m, m + 1)]


# the statement of how a PC wall's two mesh layers are stacked: worked from the centre of the wall outward
WALL_OUTER = u"v"          # the vertical bars are the outer layer, the horizontal bars the inner


CTX = [None]               # the settings being shown, for output fields that need other sections


def wall_layers(st):
    """The PC wall's mesh layers worked from the centre outward: the inner layer sits against a gap at the
    centre line, the outer layer on it, and the face cover is what is left. Returns a dict: y_in, y_out
    (mm from the centre, per face), d_in, d_out, cover, minimum, ok, faces."""
    g, v, h = st["Wall"]["geo"], st["Wall"]["vb"], st["Wall"]["hb"]
    T, gap = float(g["Tw"]), float(g.get("gap", 40))
    dv, dh = dia(v), dia(h)
    d_out, d_in = (dv, dh) if WALL_OUTER == u"v" else (dh, dv)
    faces = v.get("face") == u"Both faces"
    if faces:
        y_in, y_out = gap / 2.0 + d_in / 2.0, gap / 2.0 + d_in + d_out / 2.0
        cover = T / 2.0 - gap / 2.0 - d_in - d_out
    else:
        y_in, y_out = d_out / 2.0, -d_in / 2.0           # one layer each way on the centre line
        cover = (T - d_in - d_out) / 2.0
    need = max(float(g.get("cf1", 0)), float(g.get("cf2", 0)))
    return {"y_in": y_in, "y_out": y_out, "d_in": d_in, "d_out": d_out, "cover": cover, "minimum": need,
            "ok": cover >= need - 1e-6, "faces": faces, "gap": gap}


def wall_cover_text(v, g):
    st = CTX[0]
    if not st or "Wall" not in st:
        return u""
    L = wall_layers(st)
    if L["ok"]:
        return u"%d mm" % round(L["cover"])
    return u"%d mm, BELOW the %d mm minimum (bars are still placed)" % (round(L["cover"]), round(L["minimum"]))


def count(v, length, cover):
    off = v.get("off", 0) or 0
    return len(pos(length, cover + off, cover + off, v))


def expo_covers(exposure):
    b = {u"Internal, dry": 20, u"Internal, damp": 25, u"External": 40, u"In ground": 50}.get(exposure, 20)
    return {"Pad_b": 75, "Pad_t": max(40, b), "Pad_s": max(50, b + 10), "Col_s": b + 10, "Col_e": b + 10,
            "Wall_f1": b, "Wall_f2": b, "Wall_e": b + 10, "Beam_t": b + 10, "Beam_b": b + 10,
            "Beam_s": b + 10, "Beam_e": b + 10, "Slab_t": b, "Slab_b": b + (25 if exposure == u"In ground" else 0),
            "Slab_e": b + 10}


def ez_cfg(e):
    """The column end zones as top / bottom lengths and spacings."""
    w = e.get("where")
    c = {"topOn": False, "botOn": False, "zT": 0, "zB": 0, "sT": 0, "sB": 0}
    if w in (u"Both ends", u"Top only"):
        c.update(topOn=True, zT=e["zl"], sT=e["zs"])
    if w in (u"Both ends", u"Bottom only"):
        c.update(botOn=True, zB=e["zl"], sB=e["zs"])
    if w == u"Independent":
        c.update(topOn=True, botOn=True, zT=e["tl"], sT=e["ts"], zB=e["bl"], sB=e["bs"])
    return c


def tie_positions(g, ti, ez):
    """Tie heights from the top (mm), closer in the end zones."""
    c = ez_cfg(ez)
    a, b = g["ce"], g["H"] - g["ce"]
    zT = c["zT"] if c["topOn"] else 0
    zB = c["zB"] if c["botOn"] else 0
    if (c["topOn"] or c["botOn"]) and zT + zB < b - a:
        top, bot = [a], [b]
        if c["topOn"]:
            top, y = [], a
            while y <= zT + g["ce"] + 0.01:
                top.append(y)
                y += c["sT"]
        if c["botOn"]:
            bot, y = [], b
            while y >= g["H"] - zB - g["ce"] - 0.01:
                bot.append(y)
                y -= c["sB"]
        lo, hi = top[-1], bot[-1]
        gap = hi - lo
        n = max(1, int(math.ceil(gap / ti["sp"] - 0.001)))
        mid = [lo + gap * i / float(n) for i in range(1, n)]
        return top + mid + list(reversed(bot))
    gap = b - a
    n = max(1, int(math.ceil(gap / ti["sp"] - 0.001)))
    return [a + gap * j / float(n) for j in range(n + 1)]


# Drossbach duct (Construction Techniques Ltd data sheet, June 2013): internal dia -> outside dia over ribs, mm.
# 0.30 mm galvanised corrugated strip steel, standard length 6.0 m.
DROSSBACH = [(33, 38), (36, 41), (39, 44), (42, 47), (45, 50), (48, 53), (51, 56), (54, 59), (57, 61), (60, 67),
             (63, 70), (66, 73), (69, 76), (72, 79), (75, 82), (78, 85), (81, 88), (85, 92), (90, 97), (95, 102),
             (102, 107), (107, 114)]
DROSSBACH_OUT = dict(DROSSBACH)
DROSSBACH_OPTS = [u"%d" % a for a, _b in DROSSBACH]


def duct_outside(v):
    """Outside diameter over the ribs of the chosen Drossbach duct, mm."""
    try:
        return DROSSBACH_OUT.get(int(v["size"]), int(v["size"]) + 5)
    except (KeyError, ValueError, TypeError):
        return 0


MARK_OPTS = [u"(no marks in the model)"]       # Mark and Type Mark values, filled when the window opens
TARGET_MODES = [u"Pick in model", u"Current selection", u"By Mark", u"By Type Mark"]


# Strata typical nib tables (sheet 017b): rows are (nib height up to, values)
NIB_TABLES = {
    u"J": {"w": u"80 to 190 mm", "face": u"Centre", "link": False,
           "rows": [(250, {"hrows": 1, "ht": u"Ø10", "vt": u"Ø10"}), (500, {"hrows": 2, "ht": u"Ø12", "vt": u"Ø12"})]},
    u"C": {"w": u"200 to 350 mm", "face": u"Both faces", "link": False,
           "rows": [(250, {"hrows": 1, "ht": u"Ø10", "vt": u"Ø10"}), (500, {"hrows": 2, "ht": u"Ø12", "vt": u"Ø12"})]},
    u"K": {"w": u"140 to 240 mm, 45° chamfer", "face": u"Centre", "link": True,
           "rows": [(250, {"hrows": 1, "ht": u"Ø10", "vt": u"Ø12"}), (500, {"hrows": 2, "ht": u"Ø12", "vt": u"Ø12"})]},
    u"L": {"w": u"140 to 240 mm, 45° chamfer, dowelled", "face": u"Centre", "link": True,
           "rows": [(250, {"hrows": 1, "ht": u"Ø10", "vt": u"Ø12", "emb": 150}),
                    (500, {"hrows": 2, "ht": u"Ø12", "vt": u"Ø12", "emb": 200})]},
}


def nib_row(table, height):
    """The table row for a nib height (the last row when it is taller than the table)."""
    rows = NIB_TABLES[table]["rows"]
    for top, vals in rows:
        if height <= top:
            return top, vals
    return rows[-1]


def _nib_row_text(v, g):
    top, r = nib_row(v["table"], g["Hw"])
    t = NIB_TABLES[v["table"]]
    return u"up to %d: %d x %s horizontal, %s %s-300 vertical" % (
        top, r["hrows"], r["ht"], r["vt"], u"link" if t["link"] else u"bar")


def nib_effective(st):
    """The settings with the typical table's bars laid over the Nib sections
    (a copy; the window's own values are left alone)."""
    out = copy.deepcopy(st)
    n = out["Nib"]
    if n["tbl"]["on"]:
        t = NIB_TABLES[n["tbl"]["table"]]
        _top, r = nib_row(n["tbl"]["table"], n["geo"]["Hw"])
        n["vb"].update(shape=u"Link" if t["link"] else u"Bars", face=t["face"], type=r["vt"], sp=300)
        if r.get("emb"):
            n["vb"]["embed"] = r["emb"]
        n["hb"].update(face=t["face"], type=r["ht"], rows=r["hrows"])
    return out


# ── THE SPEC ────────────────────────────────────────────────────────────────

def _spaced(label, sp, colour=u"#c0392b"):
    return [H(label), K("on", u"Include", True), S("type", u"Rebar type", TYPES, u"Ø12"),
            S("mode", u"Define distribution by", [u"Spacing", u"Quantity"]),
            N("sp", u"Spacing", sp, u"mm", 25, 600, en=lambda v, g: v["mode"] == u"Spacing"),
            N("qty", u"Quantity", 10, u"", 2, 200, int=True, en=lambda v, g: v["mode"] == u"Quantity"),
            N("o1", u"Start offset", 50, u"mm", 0, 300), N("o2", u"End offset", 50, u"mm", 0, 300),
            C("col", u"Bar colour", colour)]


def _free_size(v, g):
    """Size boxes are locked while the element has a custom outline read from the model."""
    return not v.get("shape")


def _faced(label, sp, colour=u"#c0392b"):
    a = _spaced(label, sp, colour)
    a.insert(3, S("face", u"Faces", [u"Both faces", u"One face"]))
    return a


def _pad_bars(d):
    across = "B" if d == "A" else "A"
    return [H(u"Bottom bars running along " + d), C("col", u"Bar colour", u"#c0392b" if d == "A" else u"#378ADD"),
            S("type", u"Rebar type", TYPES, u"Ø12"), S("mode", u"Distribute by", [u"Spacing", u"Quantity"]),
            N("sp", u"Spacing", 200, u"mm", 50, 400, en=lambda v, g: v["mode"] == u"Spacing"),
            N("qty", u"Quantity", 10, u"", 2, 80, int=True, en=lambda v, g: v["mode"] == u"Quantity"),
            N("off", u"Edge offset", 50, u"mm", 0, 300),
            O("n", u"Bars across " + across, lambda v, g: count(v, g["B"] if d == "A" else g["A"], g["cs"])),
            H(u"Area check"), N("req", u"Required area", 8, u"cm²", 0, 500),
            O("prov", u"Provided area",
              lambda v, g: u"%.2f" % (count(v, g["B"] if d == "A" else g["A"], g["cs"]) * area(v) / 100.0), u"cm²"),
            O("state", u"", None),
            H(u"Ends"), S("end", u"End detail", [u"Straight", u"U hook up", u"135° hook"], u"U hook up"),
            K("auto", u"Automatic hook lengths", True),
            N("hl", u"Hook length", 300, u"mm", 0, 1000, en=lambda v, g: (not v["auto"]) and v["end"] != u"Straight"),
            T("mark", u"Bar mark", u"0")]


def _cov(k, l, d):
    return N(k, l, d, u"mm", 10, 150, en=lambda v, g: not LINK[0])


# the "use these covers everywhere" switch, read by _cov (set by sync_covers)
LINK = [True]


def _cov_fields():
    d = expo_covers(u"Internal, dry")
    a = [H(u"Cover"), K("link", u"Use these covers in every host", True),
         S("exp", u"Exposure (fills the covers below)", EXPOSURES)]
    last = ""
    for h, _gk, key, label in COVKEYS:
        if h != last:
            a.append(H(h))
            last = h
        a.append(N(key, label, d[key], u"mm", 10, 150))
    return a


def _own_cov(v, g):
    """A wall's covers follow the standard (All hosts) until it is set to override them."""
    return bool(v.get("cov_own")) or not LINK[0]


def _rect(v, g):
    return g["shape"] == u"Rectangular"


def _round(v, g):
    return g["shape"] != u"Rectangular"


def _on(v, g):
    return bool(v.get("on"))


def _build():
    spec = {}
    spec["Pad"] = {"tree": [(u"Geometry", "geo"), (u"Bottom bars along A", "bx"), (u"Bottom bars along B", "by"),
                            (u"Top mesh", "tp"), (u"Column starter bars", "sb")],
                   "sec": {"geo": [H(u"Pad size"), N("A", u"Length A", 2400, u"mm", 600, 8000),
                                   N("B", u"Width B", 2000, u"mm", 600, 8000), N("D", u"Depth", 500, u"mm", 200, 1500),
                                   _cov("cb", u"Cover bottom", 75), _cov("ct", u"Cover top", 40),
                                   _cov("cs", u"Cover sides", 50),
                                   H(u"Column on the pad"), N("cw", u"Column width", 400, u"mm", 100, 1500),
                                   N("cd", u"Column depth", 400, u"mm", 100, 1500)],
                           "bx": _pad_bars("A"), "by": _pad_bars("B"),
                           "tp": [H(u"Top mesh"), K("on", u"Include (for thick or heavily loaded pads)", False),
                                  C("col", u"Bar colour", u"#378ADD"),
                                  S("type", u"Rebar type", TYPES, u"Ø12", en=_on),
                                  N("sx", u"Spacing along A", 300, u"mm", 100, 500, en=_on),
                                  N("sy", u"Spacing along B", 300, u"mm", 100, 500, en=_on)],
                           "sb": [H(u"Column starter bars"), C("col", u"Bar colour", u"#D85A30"),
                                  N("nx", u"Bars along column width", 3, u"", 2, 10, int=True),
                                  N("ny", u"Bars along column depth", 3, u"", 2, 10, int=True),
                                  O("tot", u"Total starter bars", lambda v, g: 2 * (v["nx"] + v["ny"]) - 4),
                                  S("type", u"Rebar type", TYPES, u"Ø16"),
                                  K("linkLap", u"Lap follows the column's bottom end zone (L inf)", True),
                                  N("lap", u"Lap above the pad", 800, u"mm", 100, 3000,
                                    en=lambda v, g: not v["linkLap"]),
                                  S("foot", u"Foot into the pad", [u"Straight", u"90° bend", u"Full depth"], u"90° bend"),
                                  N("fl", u"Foot length", 300, u"mm", 0, 1000, en=lambda v, g: v["foot"] == u"90° bend"),
                                  H(u"Ties in the pad"), K("ties", u"Place ties", True),
                                  S("ttype", u"Tie type", TYPES, u"Ø10", en=lambda v, g: v["ties"]),
                                  N("tq", u"Number of ties", 3, u"", 1, 10, int=True, en=lambda v, g: v["ties"])]}}
    zone = lambda v, g: v["where"] in (u"Both ends", u"Top only", u"Bottom only")
    indep = lambda v, g: v["where"] == u"Independent"
    spec["Column"] = {"tree": [(u"Geometry", "geo"), (u"Main bars", "mb"), (u"Corner bars", "cb"),
                               (u"Ties and spiral", "ti"), (u"End zones", "ez")],
                      "sec": {"geo": [H(u"Column"), S("shape", u"Shape", [u"Rectangular", u"Circular", u"Spiral pile"]),
                                      N("W", u"Width", 400, u"mm", 150, 1500, en=_rect),
                                      N("Dp", u"Depth", 400, u"mm", 150, 1500, en=_rect),
                                      N("Dm", u"Diameter", 450, u"mm", 200, 1500, en=_round),
                                      N("H", u"Height", 3000, u"mm", 1000, 12000),
                                      _cov("cs", u"Cover to ties (sides)", 30), _cov("ce", u"Cover at ends", 30)],
                              "mb": [H(u"Main bars"), C("col", u"Bar colour"), S("type", u"Rebar type", TYPES, u"Ø20"),
                                     N("nx", u"Bars along width", 3, u"", 2, 10, int=True, en=_rect),
                                     N("ny", u"Bars along depth", 3, u"", 2, 10, int=True, en=_rect),
                                     N("qty", u"Bars around the circle", 8, u"", 6, 40, int=True, en=_round),
                                     O("tot", u"Total bars", lambda v, g: _col_total(v, g)),
                                     O("prov", u"Provided area", lambda v, g: u"%.2f" % (_col_total(v, g) * area(v) / 100.0), u"cm²"),
                                     H(u"Splices"), S("splice", u"Splice type", [u"Lapped", u"Mechanical coupler", u"Starter bars"]),
                                     O("lap", u"Lap length for this bar (40 x diameter)", lambda v, g: 40 * dia(v), u"mm"),
                                     H(u"Bar ends"), N("pt", u"Projection at top", 0, u"mm", 0, 3000),
                                     N("pb", u"Projection at base", 0, u"mm", 0, 3000)],
                              "cb": [H(u"Corner bars"), K("on", u"Larger corner bars", False, en=_rect),
                                     S("type", u"Rebar type", TYPES, u"Ø25", en=lambda v, g: v["on"] and g["shape"] == u"Rectangular"),
                                     C("col", u"Bar colour", u"#E0A030")],
                              "ti": [H(u"Ties and spiral"), S("type", u"Rebar type", TYPES, u"Ø10"),
                                     N("sp", u"Spacing (spiral: pitch)", 200, u"mm", 50, 500),
                                     S("tshape", u"Tie shape", [u"Rectangular", u"Double", u"U shape"], en=_rect),
                                     K("cross", u"Cross ties on intermediate bars", True, en=_rect),
                                     N("ov", u"Spiral overlap at ends", 300, u"mm", 100, 600,
                                       en=lambda v, g: g["shape"] == u"Spiral pile"),
                                     S("ha", u"Hook angle", [u"90°", u"135°"], u"135°"),
                                     N("hl", u"Hook length", 100, u"mm", 50, 300), C("col", u"Bar colour", u"#1D9E75")],
                              "ez": [H(u"Closer spacing at the ends (the lap zones)"),
                                     S("where", u"End zones at", [u"Both ends", u"Top only", u"Bottom only", u"Independent", u"None"]),
                                     N("zl", u"Zone length (= lap length)", 800, u"mm", 100, 2000, en=zone),
                                     N("zs", u"Spacing in zone", 100, u"mm", 50, 300, en=zone),
                                     N("tl", u"Top zone length (L sup)", 800, u"mm", 100, 2000, en=indep),
                                     N("ts", u"Top zone spacing", 100, u"mm", 50, 300, en=indep),
                                     N("bl", u"Bottom zone length (L inf)", 800, u"mm", 100, 2000, en=indep),
                                     N("bs", u"Bottom zone spacing", 100, u"mm", 50, 300, en=indep)]}}
    spec["Wall"] = {"tree": [(u"Geometry", "geo"), (u"Openings", "op"), (u"Bars around openings", "ob"),
                             (u"Vertical bars", "vb"), (u"Horizontal bars", "hb"), (u"Cross links", "xl"),
                             (u"Free ends", "we"), (u"Starter bars", "sb"), (u"Drossbach ducts", "dd"), (u"Fabrics", "fa"),
                             (u"Left stiffener", "ls"), (u"Right stiffener", "rs"), (u"Intermediate stiffeners", "is")],
                    "sec": {"geo": [H(u"Wall size"), N("Lw", u"Length", 4000, u"mm", 500, 20000, en=_free_size),
                                    N("Hw", u"Height", 2800, u"mm", 500, 10000, en=_free_size), N("Tw", u"Thickness", 200, u"mm", 100, 600, en=_free_size),
                                    _f("h", "shape", u"Outline", None),
                                    K("cov_own", u"Override the standard covers for this wall", False),
                                    N("cf1", u"Minimum cover face 1", 20, u"mm", 10, 150, en=_own_cov),
                                    N("cf2", u"Minimum cover face 2", 20, u"mm", 10, 150, en=_own_cov),
                                    N("ce", u"Cover at ends and top", 30, u"mm", 10, 150, en=_own_cov),
                                    N("gap", u"Gap at the centre between the two faces' bars", 40, u"mm", 0, 300),
                                    O("fc", u"Face cover you get", wall_cover_text)],
                            "op": [{"g": u"Detect cutouts", "btn": u"Detect cutouts from the model"}, H(u"Openings in the wall"),
                                   {"k": "rows", "t": "tbl", "l": u"Openings", "d": [{"x": 1500, "y": 800, "w": 900, "h": 1200, "kind": u"Window"}],
                                    "cols": [("x", u"x (mm)", 0, 19000), ("y", u"y (mm)", 0, 9000), ("w", u"width", 100, 5000),
                                             ("h", u"height", 100, 5000), ("kind", u"Type", [u"Door", u"Window", u"Other"])]}],
                            "ob": [H(u"Bars around openings"), K("on", u"Add bars around every opening", True),
                                   S("type", u"Rebar type", TYPES, u"Ø12"), C("col", u"Bar colour", u"#E0A030"),
                                   N("jq", u"Jamb bars each side", 2, u"", 0, 6, int=True),
                                   N("hq", u"Head and sill bars", 2, u"", 0, 6, int=True),
                                   N("dq", u"Diagonal bars per corner", 1, u"", 0, 4, int=True),
                                   N("do", u"Diagonal offset from corner", 75, u"mm", 0, 500),
                                   N("ex", u"Extend beyond opening", 500, u"mm", 150, 1500),
                                   K("cut", u"Stop wall bars at openings", True)],
                            "vb": _faced(u"Vertical bars", 200) + [K("hook", u"Hook the top round the top horizontal bar", True)],
                            "hb": _faced(u"Horizontal bars", 200, u"#378ADD"),
                            "xl": [H(u"Cross links between faces"), K("on", u"Include", True),
                                   S("type", u"Rebar type", TYPES, u"Ø8"),
                                   N("sv", u"Vertical spacing", 400, u"mm", 100, 800, en=_on),
                                   N("sh", u"Horizontal spacing", 400, u"mm", 100, 800, en=_on),
                                   S("ha", u"Hook angle", [u"90°", u"135°"], u"135°")],
                            "we": [H(u"U-bars at free ends"), K("on", u"Include", True),
                                   S("type", u"Rebar type", TYPES, u"Ø12"),
                                   N("sp", u"Spacing", 200, u"mm", 50, 400, en=_on),
                                   N("leg", u"Leg length", 400, u"mm", 100, 1000, en=_on),
                                   S("orient", u"U-bar orientation", [u"Auto", u"Flat in plan", u"Upright"], u"Auto", en=_on)],
                            "sb": [H(u"Starter bars from below"), K("on", u"Include", True),
                                   S("type", u"Rebar type", TYPES, u"Ø12"),
                                   N("sp", u"Spacing", 300, u"mm", 50, 600, en=_on),
                                   N("lap", u"Lap above the joint", 600, u"mm", 200, 2000, en=_on),
                                   S("foot", u"Foot", [u"Straight", u"90° bend"], u"90° bend")],
                            "dd": [H(u"Drossbach ducts (formers for starter bars and connections)"),
                                   K("on", u"Include", False), C("col", u"Duct colour", u"#7F8C8D"),
                                   S("size", u"Internal diameter", DROSSBACH_OPTS, u"51", en=_on),
                                   O("out", u"Outside diameter over ribs", lambda v, g: duct_outside(v), u"mm"),
                                   S("where", u"At", [u"Bottom edge", u"Top edge", u"Both edges"], u"Bottom edge", en=_on),
                                   N("sp", u"Spacing", 400, u"mm", 100, 1500, en=_on),
                                   N("off", u"First duct from each end", 200, u"mm", 50, 1000, en=_on),
                                   N("len", u"Duct length", 400, u"mm", 100, 1500, en=_on),
                                   S("face", u"Across the thickness", [u"Centre", u"Face 1", u"Face 2"], u"Centre", en=_on),
                                   K("skip", u"Leave out ducts that meet an opening", True, en=_on)],
                            "fa": [H(u"Fabrics"), K("on", u"Use fabric mesh", False),
                                   S("mesh", u"Mesh", [u"SL82", u"SL92", u"SL102", u"RL1218"], en=_on),
                                   S("lay", u"Layers", [u"One face", u"Both faces"], en=_on)],
                            "ls": _spaced(u"Left stiffener", 150, u"#D85A30"),
                            "rs": _spaced(u"Right stiffener", 150, u"#D85A30"),
                            "is": _spaced(u"Intermediate stiffeners", 300, u"#D85A30")}}
    spec["Block"] = {"tree": [(u"Geometry", "geo"), (u"Openings", "op"), (u"Core bars", "vb"), (u"Bond beams", "hb"),
                              (u"Lintels", "lt"), (u"End links", "el"), (u"Corners and tees", "cn")],
                     "sec": {"geo": [H(u"Block wall"), N("Lw", u"Length", 6000, u"mm", 600, 30000),
                                     N("Hw", u"Height", 2400, u"mm", 400, 8000),
                                     N("Tw", u"Block thickness", 190, u"mm", 90, 390),
                                     O("courses", u"Courses of 200", lambda v, g: u"%d" % round(g["Hw"] / 200.0))],
                             "op": [{"g": u"Detect cutouts", "btn": u"Detect cutouts from the model"}, H(u"Openings in the wall (the model's own are used when you Apply)"),
                                    {"k": "rows", "t": "tbl", "l": u"Openings",
                                     "d": [{"x": 2000, "y": 800, "w": 1200, "h": 1200, "kind": u"Window"}],
                                     "cols": [("x", u"x (mm)", 0, 29000), ("y", u"y (mm)", 0, 7000), ("w", u"width", 100, 5000),
                                              ("h", u"height", 100, 5000), ("kind", u"Type", [u"Door", u"Window", u"Other"])]}],
                             "vb": [H(u"Vertical bars in the cores"), K("on", u"Include", True), C("col", u"Bar colour"),
                                    S("type", u"Rebar type", TYPES, u"Ø12", en=_on),
                                    N("sp", u"Core spacing", 800, u"mm", 200, 1600, en=_on),
                                    N("end", u"First bar from the wall end", 100, u"mm", 0, 400, en=_on),
                                    N("below", u"Start below the base (into the footing)", 0, u"mm", 0, 1500, en=_on),
                                    N("top", u"Stop below the top", 100, u"mm", 0, 400, en=_on),
                                    N("jamb", u"Jamb bar from the opening", 100, u"mm", 0, 400, en=_on),
                                    N("head", u"Over and under bars stop from the opening", 40, u"mm", 0, 400, en=_on)],
                             "hb": [H(u"Bond beam bars"), K("on", u"Include", True), C("col", u"Bar colour", u"#378ADD"),
                                    S("type", u"Rebar type", TYPES, u"Ø12", en=_on),
                                    N("count", u"Bars in the beam", 1, u"", 1, 2, int=True, en=_on),
                                    N("every", u"Bond beam every", 800, u"mm", 200, 1600, en=_on),
                                    K("top", u"Bond beam in the top course", True, en=_on),
                                    N("end", u"Stop from a free end", 50, u"mm", 0, 300, en=_on)],
                             "lt": [H(u"Lintel and sill bars"), K("on", u"Include", True), C("col", u"Bar colour", u"#E0A030"),
                                    S("type", u"Rebar type", TYPES, u"Ø16", en=_on),
                                    N("count", u"Bars over the opening", 2, u"", 1, 2, int=True, en=_on),
                                    N("bearing", u"Bearing past each jamb", 600, u"mm", 200, 1500, en=_on),
                                    N("gap", u"Gap between a pair", 120, u"mm", 40, 300, en=_on),
                                    N("head", u"Over the opening's head", 40, u"mm", 0, 200, en=_on),
                                    K("sill", u"Sill bars under the opening", False, en=_on),
                                    K("link", u"Links round the lintel bars", False, en=_on),
                                    S("ltype", u"Link type", TYPES, u"Ø10", en=lambda v, g: v["on"] and v["link"]),
                                    N("lsp", u"Link spacing", 100, u"mm", 50, 400, en=lambda v, g: v["on"] and v["link"])],
                             "el": [H(u"Links at a free wall end"), K("on", u"Include", False),
                                    N("gap", u"Distance between the two end bars", 200, u"mm", 100, 600, en=_on),
                                    S("type", u"Link type", TYPES, u"Ø10", en=_on),
                                    N("sp", u"Link spacing", 100, u"mm", 50, 400, en=_on)],
                             "cn": [H(u"L-bars at corners and tees"), K("on", u"Include", True),
                                    N("leg", u"Leg length", 600, u"mm", 200, 1500, en=_on)]}}
    spec["Nib"] = {"tree": [(u"Geometry", "geo"), (u"Typical table", "tbl"), (u"Vertical bars", "vb"), (u"Horizontal bars", "hb"),
                            (u"Top bars", "tp"), (u"Free ends", "fe")],
                   "sec": {"geo": [H(u"Nib or in-situ wall"), N("Lw", u"Length", 3000, u"mm", 300, 30000),
                                   N("Hw", u"Height", 1000, u"mm", 300, 6000), N("Tw", u"Thickness", 200, u"mm", 100, 600),
                                   N("cf1", u"Cover face 1", 30, u"mm", 10, 150), N("cf2", u"Cover face 2", 30, u"mm", 10, 150),
                                   N("ce", u"Cover at ends and top", 30, u"mm", 10, 150)],
                           "tbl": [H(u"Strata typical nib tables"),
                                   K("on", u"Take the bars from the table, by nib height", True),
                                   S("table", u"Table", [u"J", u"C", u"K", u"L"], en=_on),
                                   O("wide", u"Nib width it covers", lambda v, g: NIB_TABLES[v["table"]]["w"]),
                                   O("row", u"Row used for this height", lambda v, g: _nib_row_text(v, g))],
                           "vb": [H(u"Vertical bars (from the slab or beam below)"), C("col", u"Bar colour"),
                                  S("shape", u"Bar shape", [u"Bars", u"Link"]),
                                  S("face", u"Faces", [u"Both faces", u"One face", u"Centre"]),
                                  S("type", u"Rebar type", TYPES, u"Ø12"),
                                  N("sp", u"Spacing", 200, u"mm", 75, 600),
                                  S("foot", u"Foot into the base", [u"90° bend", u"Straight", u"Full depth"], u"90° bend"),
                                  N("embed", u"Embedment below the nib", 400, u"mm", 100, 1500),
                                  N("fl", u"Foot length", 300, u"mm", 0, 1000, en=lambda v, g: v["foot"] == u"90° bend")],
                           "hb": [H(u"Horizontal bars"), C("col", u"Bar colour", u"#378ADD"),
                                  S("face", u"Faces", [u"Both faces", u"One face", u"Centre"]),
                                  S("type", u"Rebar type", TYPES, u"Ø10"),
                                  N("sp", u"Spacing", 200, u"mm", 75, 600, en=lambda v, g: v["rows"] == 0),
                                  N("rows", u"Rows up the height (0 = by spacing)", 0, u"", 0, 10, int=True)],
                           "tp": [H(u"Top bars"), K("on", u"Include", True), C("col", u"Bar colour", u"#E0A030"),
                                  S("type", u"Rebar type", TYPES, u"Ø12", en=_on),
                                  N("qty", u"Bars along the top", 2, u"", 1, 4, int=True, en=_on)],
                           "fe": [H(u"U-bars at free ends"), K("on", u"Include", False),
                                  S("type", u"Rebar type", TYPES, u"Ø10", en=_on),
                                  N("sp", u"Spacing", 200, u"mm", 50, 400, en=_on),
                                  N("leg", u"Leg length", 400, u"mm", 100, 1000, en=_on)]}}
    spec["Beam"] = {"tree": [(u"Geometry", "geo"), (u"Top bars", "tb"), (u"Bottom bars", "bb"),
                             (u"Side face bars", "sf"), (u"Stirrups", "st"), (u"Anchorage at supports", "an")],
                    "sec": {"geo": [H(u"Beam size"), N("Ls", u"Span", 6000, u"mm", 1000, 20000),
                                    N("Wb", u"Width", 300, u"mm", 150, 1000), N("Hb", u"Depth", 600, u"mm", 200, 1500),
                                    _cov("ct", u"Cover top", 30), _cov("cb", u"Cover bottom", 30),
                                    _cov("cs", u"Cover sides", 30), _cov("ce", u"Cover at ends", 30)],
                            "tb": [H(u"Top bars"), C("col", u"Bar colour", u"#378ADD"), S("type", u"Rebar type", TYPES, u"Ø16"),
                                   N("qs", u"Bars at supports", 3, u"", 2, 10, int=True),
                                   N("qm", u"Bars at mid span", 2, u"", 2, 10, int=True),
                                   N("ex", u"Extend into span from support", 1500, u"mm", 0, 6000),
                                   O("prov", u"Provided at supports", lambda v, g: u"%.2f" % (v["qs"] * area(v) / 100.0), u"cm²")],
                            "bb": [H(u"Bottom bars"), C("col", u"Bar colour", u"#D85A30"), S("type", u"Rebar type", TYPES, u"Ø20"),
                                   N("layers", u"Layers", 1, u"", 1, 3, int=True),
                                   N("qty", u"Bars per layer", 4, u"", 2, 10, int=True),
                                   N("gap", u"Gap between layers", 25, u"mm", 20, 100), K("full", u"Run full length", True),
                                   O("prov", u"Provided area", lambda v, g: u"%.2f" % (v["layers"] * v["qty"] * area(v) / 100.0), u"cm²")],
                            "sf": [H(u"Side face bars"), K("auto", u"Add automatically when depth is 700 mm or more", True),
                                   K("on", u"Include", False, en=lambda v, g: not v["auto"]),
                                   S("type", u"Rebar type", TYPES, u"Ø10"), N("q", u"Bars each side", 2, u"", 1, 6, int=True),
                                   C("col", u"Bar colour", u"#9b59b6"),
                                   O("eff", u"Included for this beam", lambda v, g: u"Yes" if (g["Hb"] >= 700 if v["auto"] else v["on"]) else u"No")],
                            "st": [H(u"Stirrups"), S("type", u"Rebar type", TYPES, u"Ø10"),
                                   N("s1", u"Spacing near supports", 100, u"mm", 50, 300),
                                   N("s2", u"Spacing mid span", 200, u"mm", 75, 400),
                                   N("zl", u"Support zone length", 1200, u"mm", 200, 3000),
                                   S("legs", u"Legs", [u"2", u"4", u"6"]), S("shape", u"Shape", [u"Closed", u"Open U", u"Double"]),
                                   S("ha", u"Hook angle", [u"90°", u"135°"], u"135°"), C("col", u"Bar colour", u"#1D9E75")],
                            "an": [H(u"Anchorage"), S("how", u"Bottom bars at supports", [u"Straight", u"Hooked", u"Bent up"], u"Hooked"),
                                   N("len", u"Anchorage length", 400, u"mm", 100, 1500),
                                   N("hl", u"Hook length", 150, u"mm", 0, 600, en=lambda v, g: v["how"] == u"Hooked")]}}
    spec["Slab"] = {"tree": [(u"Geometry", "geo"), (u"Openings", "op"), (u"Bottom mesh", "bm"), (u"Top mesh", "tm"),
                             (u"Edge bars", "eb"), (u"Support top bars", "su"), (u"Opening bars", "ob")],
                    "sec": {"geo": [H(u"Slab size"), N("A", u"Length A", 6000, u"mm", 1000, 20000, en=_free_size),
                                    N("Bs", u"Width B", 4500, u"mm", 1000, 20000, en=_free_size), N("t", u"Thickness", 200, u"mm", 100, 600, en=_free_size),
                                    _f("h", "shape", u"Outline", None),
                                    _cov("ct", u"Cover top", 20), _cov("cb", u"Cover bottom", 20),
                                    _cov("ce", u"Cover at edges", 30)],
                            "op": [{"g": u"Detect cutouts", "btn": u"Detect cutouts from the model"}, H(u"Openings in the slab"),
                                   {"k": "rows", "t": "tbl", "l": u"Openings", "d": [{"x": 2400, "y": 1600, "w": 1200, "h": 1000}],
                                    "cols": [("x", u"x (mm)", 0, 19000), ("y", u"y (mm)", 0, 19000),
                                             ("w", u"width", 100, 5000), ("h", u"height", 100, 5000)]}],
                            "bm": [H(u"Bottom mesh"), C("col", u"Bar colour"), S("type", u"Rebar type", TYPES, u"Ø12"),
                                   N("sx", u"Spacing along x", 200, u"mm", 50, 400), N("sy", u"Spacing along y", 200, u"mm", 50, 400)],
                            "tm": [H(u"Top mesh"), K("on", u"Include", True), C("col", u"Bar colour", u"#378ADD"),
                                   S("type", u"Rebar type", TYPES, u"Ø10", en=_on),
                                   N("sx", u"Spacing along x", 250, u"mm", 50, 400, en=_on),
                                   N("sy", u"Spacing along y", 250, u"mm", 50, 400, en=_on)],
                            "eb": [H(u"Edge bars"), K("on", u"Include", False), C("col", u"Bar colour", u"#9b59b6"),
                                   S("type", u"Rebar type", TYPES, u"Ø12", en=_on),
                                   N("sp", u"Spacing", 200, u"mm", 50, 400, en=_on),
                                   N("len", u"Length in from edge", 600, u"mm", 200, 2000, en=_on)],
                            "su": [H(u"Top bars over supports"), K("on", u"Include", False),
                                   S("type", u"Rebar type", TYPES, u"Ø12", en=_on),
                                   N("sp", u"Spacing", 200, u"mm", 50, 400, en=_on),
                                   N("ex", u"Extend into slab", 1000, u"mm", 300, 3000, en=_on)],
                            "ob": [H(u"Bars around openings"), K("on", u"Add bars around every opening", True),
                                   S("type", u"Rebar type", TYPES, u"Ø12"), C("col", u"Bar colour", u"#E0A030"),
                                   N("cq", u"Corner bars per corner", 2, u"", 0, 6, int=True),
                                   N("tq", u"Trimmer bars per side", 2, u"", 0, 6, int=True),
                                   N("ex", u"Extend beyond opening", 500, u"mm", 150, 1500),
                                   K("cut", u"Stop mesh bars at openings", True)]}}
    spec["Stair"] = {"tree": [(u"Stair", "geo"), (u"Footing", "ft"), (u"Main bars", "mb"), (u"Bars across", "ac"),
                              (u"Landing mesh", "ms"), (u"Covers", "cv")],
                     "sec": {"geo": [{"g": u"Copy a stair", "btn": u"Import from model element", "act": "stair_import"},
                                     H(u"What Apply does"),
                                     S("act", u"Apply", [u"Make the stair and reinforce it", u"Make the stair and footing, no bars", u"Make the stair only",
                                                         u"Reinforce a stair already in the model"]),
                                     H(u"Position"), S("level", u"Level", STAIR_LEVELS),
                                     S("work", u"Set the", [u"Top", u"Base", u"Top of tread 1"]),
                                     N("rl", u"RL of that point above the level", 0, u"mm", -20000, 20000),
                                     N("steps", u"Steps (risers)", 4, u"", 1, 60, int=True),
                                     H(u"Size"), N("width", u"Width", 1200, u"mm", 600, 4000),
                                     N("riser", u"Riser (greatest)", 180, u"mm", 100, 250),
                                     N("going", u"Going", 300, u"mm", 200, 450),
                                     N("waist", u"Waist (SD, square to the slope)", 100, u"mm", 80, 400),
                                     N("landing", u"Landing thickness", 100, u"mm", 80, 400),
                                     N("tl", u"Top landing length (0 = the least)", 0, u"mm", 0, 6000),
                                     K("rails", u"Keep the stair's railings", False)],
                             "ft": [H(u"Stair Footing under the first step"), K("on", u"Place a footing", True),
                                    N("w", u"Footing width (FW)", 250, u"mm", 100, 1500, en=_on),
                                    N("d", u"Footing depth (FD)", 250, u"mm", 100, 1500, en=_on)],
                             "mb": [H(u"Main bars down the soffit"), K("on", u"Include", True),
                                    S("type", u"Rebar type", TYPES, u"Ø12", en=_on),
                                    N("sp", u"Spacing across the stair", 450, u"mm", 50, 600, en=_on),
                                    S("hook", u"Hook into the footing", [u"180° hook", u"135° hook", u"90° hook", u"No hook"], en=_on),
                                    N("lap", u"Leg into the top landing", 300, u"mm", 100, 1500, en=_on),
                                    C("col", u"Bar colour", u"#c0392b")],
                             "ac": [H(u"Bars across, up the slope"), K("on", u"Include", True),
                                    S("type", u"Rebar type", TYPES, u"Ø12", en=_on),
                                    N("sp", u"Spacing up the slope", 300, u"mm", 50, 600, en=_on),
                                    C("col", u"Bar colour", u"#378ADD")],
                             "ms": [H(u"Mesh in the top landing"), K("on", u"Include", False),
                                    S("type", u"Rebar type", TYPES, u"Ø8", en=_on),
                                    N("sp", u"Spacing, both ways", 200, u"mm", 50, 400, en=_on),
                                    C("col", u"Bar colour", u"#1D9E75")],
                             "cv": [H(u"Cover and clearances"), N("ct", u"Top cover", 35, u"mm", 10, 100),
                                    N("cs", u"Soffit cover (minimum)", 70, u"mm", 20, 150),
                                    N("cc", u"Clear below the step corners", 50, u"mm", 20, 150),
                                    N("cside", u"Side cover", 40, u"mm", 10, 100),
                                    N("cb", u"Footing bottom cover", 50, u"mm", 20, 150),
                                    N("ce", u"Footing end cover", 50, u"mm", 20, 150)]}}
    spec["All"] = {"tree": [(u"Hosts", "hosts"), (u"Covers", "cov"), (u"Standard and detailing", "std"),
                            (u"Updates and hand edits", "upd"), (u"Bar marks and tags", "tag")],
                   "sec": {"hosts": [H(u"Include in this run"), K("iPad", u"Pad", True), K("iColumn", u"Column", True),
                                     K("iWall", u"PC wall", True), K("iBlock", u"Block wall", True), K("iNib", u"Nib / in-situ wall", True), K("iBeam", u"Beam", True), K("iSlab", u"Slab", True), K("iStair", u"Stair", True),
                                     H(u"When the rules run"),
                                     S("mode", u"Mode", [u"Keep updated when the model changes", u"Apply once", u"On request"])],
                           "cov": _cov_fields(),
                           "std": [H(u"Standard"), S("std", u"Bar standard", [u"Project default", u"NZ", u"EN 1992", u"ACI 318"]),
                                   S("lap", u"Lap lengths", [u"By standard", u"Fixed multiple of diameter"]),
                                   N("lapx", u"Lap multiple of diameter", 40, u"x", 20, 80, en=lambda v, g: v["lap"] != u"By standard"),
                                   N("stock", u"Stock bar length", 12000, u"mm", 3000, 15000),
                                   N("minsp", u"Minimum clear bar spacing", 25, u"mm", 15, 60),
                                   H(u"Hooks"), S("ha", u"Standard tie hook", [u"90°", u"135°"], u"135°"),
                                   N("hm", u"Hook length multiple", 6, u"x dia", 4, 12)],
                           "upd": [H(u"When the model changes"), K("auto", u"Update bars automatically", True),
                                   N("tol", u"Ignore changes smaller than", 5, u"mm", 0, 50, en=lambda v, g: v["auto"]),
                                   S("hand", u"Hand-edited bars", [u"Leave alone", u"Ask me", u"Take over"]),
                                   K("warn", u"Warn before replacing bars", True),
                                   H(u"Teamwork"), K("ws", u"Put bars on their own workset", True),
                                   T("wsname", u"Workset name", u"Rebar")],
                           "tag": [H(u"Bar marks"), K("auto", u"Number bar marks automatically", True),
                                   T("prefix", u"Mark prefix", u"R"), H(u"Tags and schedules"),
                                   K("tag", u"Tag new bars", False), K("sched", u"Add bars to the rebar schedule", True),
                                   K("col", u"Colour bars by host", True)]}}
    for h in (u"Pad", u"Column", u"Wall", u"Block", u"Nib", u"Beam", u"Slab"):
        geo = spec[h]["sec"]["geo"]
        geo[0:0] = [{"g": u"Apply to", "btn": u"Pick elements", "act": "pick"}, S("tmode", u"Elements", TARGET_MODES, u"Pick in model"),
                    S("tmark", u"Mark value", MARK_OPTS, MARK_OPTS[0],
                      en=lambda v, g: v["tmode"] in (u"By Mark", u"By Type Mark"))]
    return spec


# the level names the window fills from the model (kept as one list so the field sees them)
STAIR_LEVELS = [u"Level 1"]


def stair_values(st):
    """The stair's sizes as stair_calc.plan() gives them, with the waist raised
    to fit the bars when it is too thin; (sizes, effective SD, entered SD)."""
    g = st["Stair"]["geo"]
    rise = g["steps"] * g["riser"]
    waist = g["waist"]
    need = sc.min_waist(sc.bar_numbers(st["Stair"]))
    eff = max(waist, need)
    tl = g["tl"] if g["tl"] > 0 else None
    return sc.plan(rise, g["riser"], g["going"], eff, g["landing"], g["steps"], tl), eff, waist


def stair_info(st):
    """[(label, value, unit)] shown under the stair drawing."""
    try:
        s, eff, entered = stair_values(st)
        n = sc.bar_numbers(st["Stair"])
        plan = sc.layout(s, n)
    except ValueError:
        return []
    mb = st["Stair"]["mb"]
    w = st["Stair"]["geo"]["width"]
    span = w - 2 * st["Stair"]["cv"]["cside"] - n["main_dm"]
    nmain = int(math.ceil(span / mb["sp"] - 1e-6)) + 1 if span > 0 else 1
    if not mb["on"]:
        nmain = 0
    out = [(u"Total rise", u"%g" % round(s["rise"], 1), u"mm"), (u"Riser height", u"%.1f" % s["riser"], u"mm"), (u"Slope", u"%.1f" % s["angle"], u"deg"),
           (u"Waist used (SD)", u"%g" % eff, u"mm"), (u"Top landing", u"%g" % s["xyz"], u"mm"),
           (u"Main bars", u"%d" % nmain, u"")]
    if eff > entered + 0.01:
        out.append((u"Waist raised from", u"%g" % entered, u"mm, to fit the bars"))
    out.append((u"Bars across", u"%d" % (len(plan["across"]) + len(plan["bends"])), u""))
    return out


def _col_total(v, g):
    return 2 * (v["nx"] + v["ny"]) - 4 if g["shape"] == u"Rectangular" else v["qty"]


SPEC = _build()


# ── SETTINGS ────────────────────────────────────────────────────────────────

def defaults(host):
    """{section: {key: default}} for one host."""
    out = {}
    for sec, fields in SPEC[host]["sec"].items():
        out[sec] = {}
        for f in fields:
            if f.get("k") and f.get("t") != "o":
                out[sec][f["k"]] = copy.deepcopy(f["d"])
    return out


def all_defaults():
    st = {}
    for h in SPEC:
        st[h] = defaults(h)
    sync_covers(st)
    sync_lap(st)
    return st


def sync_covers(st):
    """When "All hosts" covers are linked, push them into each host's geometry."""
    c = st["All"]["cov"]
    LINK[0] = bool(c.get("link"))
    if not LINK[0]:
        return
    for h, gk, key, _l in COVKEYS:
        if h == "Wall" and st["Wall"]["geo"].get("cov_own"):      # this wall overrides the standard
            continue
        st[h]["geo"][gk] = c[key]


def sync_lap(st):
    """The pad's starter lap follows the column's bottom end zone."""
    c = ez_cfg(st["Column"]["ez"])
    if st["Pad"]["sb"].get("linkLap") and c["botOn"]:
        st["Pad"]["sb"]["lap"] = c["zB"]


def apply_exposure(st):
    e = expo_covers(st["All"]["cov"]["exp"])
    for k, v in e.items():
        st["All"]["cov"][k] = v
    sync_covers(st)


def dep(v, f, g):
    return (not f.get("en")) or bool(f["en"](v, g))


def is_bad(x, f):
    try:
        x = float(x)
    except (TypeError, ValueError):
        return True
    if x != x:
        return True
    if f.get("min") is not None and x < f["min"]:
        return True
    if f.get("max") is not None and x > f["max"]:
        return True
    return bool(f.get("int")) and x % 1 != 0


def output_value(f, v, g):
    return f["f"](v, g)


def validate(st):
    """Messages for values out of range in the hosts that are included."""
    errs = []
    for h in HOSTS:
        if h == "All" or not st["All"]["hosts"].get("i" + h):
            continue
        g = st[h]["geo"]
        for sec, fields in SPEC[h]["sec"].items():
            v = st[h][sec]
            for f in fields:
                if f.get("t") == "n" and dep(v, f, g) and is_bad(v[f["k"]], f):
                    errs.append(u"%s / %s (%s to %s)" % (h, f["l"], f["min"], f["max"]))
                if f.get("t") == "tbl":
                    for i, r in enumerate(v[f["k"]]):
                        for c in f["cols"]:
                            if not isinstance(c[2], list) and is_bad(r[c[0]], {"min": c[2], "max": c[3]}):
                                errs.append(u"%s / opening %d %s (%s to %s)" % (h, i + 1, c[0], c[2], c[3]))
    return errs


def payload(st):
    """What the Revit layer receives: project settings plus each included host,
    with the calculated outputs filled in."""
    out = {"project": copy.deepcopy(st["All"]), "hosts": {}}
    for h in HOSTS:
        if h == "All" or not st["All"]["hosts"].get("i" + h):
            continue
        out["hosts"][h] = {}
        for sec, fields in SPEC[h]["sec"].items():
            c = copy.deepcopy(st[h][sec])
            for f in fields:
                if f.get("t") == "o" and f.get("k") != "state":
                    c[f["k"]] = f["f"](st[h][sec], st[h]["geo"])
            out["hosts"][h][sec] = c
    return out


def merge_settings(st, loaded):
    """Put saved values over `st` (keys that no longer exist are ignored)."""
    for h, secs in (loaded.get("hosts") or loaded).items():
        if h not in st or not isinstance(secs, dict):
            continue
        for sec, vals in secs.items():
            if sec in st[h] and isinstance(vals, dict):
                for k in st[h][sec]:
                    if k in vals:
                        st[h][sec][k] = vals[k]
    if isinstance(loaded.get("project"), dict):
        for sec, vals in loaded["project"].items():
            if sec in st["All"] and isinstance(vals, dict):
                for k in st["All"][sec]:
                    if k in vals:
                        st["All"][sec][k] = vals[k]
    sync_covers(st)
    sync_lap(st)
    return st
