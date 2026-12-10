# -*- coding: utf-8 -*-
"""Foundation reinforcing: native Revit rebar hosted on a concrete pad or
strip footing.

Everything is set out in the footing's own frame, in mm:

    x  along the footing (a strip's length, a pad's family X), from its centre
    y  across the footing, from its centre, positive to the left
    z  up, from the footing's underside

and turned into model points with the footing's centre, axes and underside.

layout() is pure arithmetic (no Revit): the window draws from it and
reinforce() builds from it, so the drawing and the model cannot disagree.
Each rebar layout is a line in LAYOUTS: its key (saved in settings), the
name shown in the Rebar layout list, the kind of footing it is for and the
defaults that make it.

A footing holds up to four mats of straight bars: the bars running along x
and the bars running along y, at the bottom and (optionally) at the top.
A direction is laid out either at a spacing or as a fixed number of bars.
Each bar can turn up (bottom) or down (top) at its ends with a hook.

Bars made here carry the tag BAR_TAG in their Comments, so an update
replaces only the bars this tool made and leaves hand-drawn bars alone.
"""
import math
import System

from System.Collections.Generic import List
from Autodesk.Revit import DB
from Autodesk.Revit.DB.Structure import (Rebar, RebarStyle, RebarHookOrientation,
                                         RebarHostData, RebarCoverType, RebarShape,
                                         MultiplanarOption)

__all__ = ["Frame", "LAYOUTS", "layout_names", "layout_info", "numbers", "layout",
           "reinforce", "remove_bars", "from_host", "eid", "bar_length", "MM", "BAR_TAG",
           "tagged_bars"]

# ── CONSTANTS ───────────────────────────────────────────────────────────────

MM = 304.8
BAR_TAG = u"Seed43 Foundation Rebar"

# --- Layouts ---
# (key, name in the list, kind, defaults). The kind ("pad" or "strip") says
# which footings the layout is for. The defaults are a common NZ detail:
# 75 mm cover to the ground, 50 mm to the top, hooks turned up at the ends.
LAYOUTS = [
    (u"pad_mat", u"Pad footing - bottom mat, both ways", u"pad",
     {"cover_side": u"75", "cover_bottom": u"75", "cover_top": u"50",
      "hook": u"Standard - 90 deg.", "hook_leg": u"0",
      "bx_on": True, "bx_bar": u"HD16", "bx_mode": u"spacing", "bx_sp": u"200", "bx_n": u"4",
      "by_on": True, "by_bar": u"HD16", "by_mode": u"spacing", "by_sp": u"200", "by_n": u"4",
      "bottom_first": u"x",
      "tx_on": False, "tx_bar": u"HD12", "tx_mode": u"spacing", "tx_sp": u"300", "tx_n": u"4",
      "ty_on": False, "ty_bar": u"HD12", "ty_mode": u"spacing", "ty_sp": u"300", "ty_n": u"4",
      "top_first": u"x"}),
    (u"strip_mat", u"Strip footing - bottom bars along, cross bars across", u"strip",
     {"cover_side": u"75", "cover_bottom": u"75", "cover_top": u"50",
      "hook": u"Standard - 90 deg.", "hook_leg": u"0",
      "bx_on": True, "bx_bar": u"HD16", "bx_mode": u"number", "bx_sp": u"200", "bx_n": u"3",
      "by_on": True, "by_bar": u"HD12", "by_mode": u"spacing", "by_sp": u"300", "by_n": u"4",
      "bottom_first": u"y",
      "tx_on": False, "tx_bar": u"HD16", "tx_mode": u"number", "tx_sp": u"200", "tx_n": u"2",
      "ty_on": False, "ty_bar": u"HD12", "ty_mode": u"spacing", "ty_sp": u"300", "ty_n": u"4",
      "top_first": u"y"}),
    (u"strip_cage", u"Strip footing - bottom and top bars along, cross bars across", u"strip",
     {"cover_side": u"75", "cover_bottom": u"75", "cover_top": u"50",
      "hook": u"Standard - 90 deg.", "hook_leg": u"0",
      "bx_on": True, "bx_bar": u"HD16", "bx_mode": u"number", "bx_sp": u"200", "bx_n": u"3",
      "by_on": True, "by_bar": u"HD12", "by_mode": u"spacing", "by_sp": u"300", "by_n": u"4",
      "bottom_first": u"y",
      "tx_on": True, "tx_bar": u"HD16", "tx_mode": u"number", "tx_sp": u"200", "tx_n": u"3",
      "ty_on": False, "ty_bar": u"HD12", "ty_mode": u"spacing", "ty_sp": u"300", "ty_n": u"4",
      "top_first": u"y"}),
]

# the four mats: (key prefix, name, which face)
MATS = ((u"b", u"x"), (u"b", u"y"), (u"t", u"x"), (u"t", u"y"))


# ── HELPERS (private to this file) ──────────────────────────────────────────

def _ft(mm):
    return mm / MM


def _name(element):
    try:
        return DB.Element.Name.GetValue(element)
    except Exception:
        return u""


def eid(element_id):
    """Integer value of an ElementId on any Revit (Value from 2024)."""
    try:
        return element_id.Value
    except AttributeError:
        return element_id.IntegerValue


def _curves(curves):
    out = List[DB.Curve]()
    for c in curves:
        out.Add(c)
    return out


def _spread(a, b, n):
    """n values from a to b, evenly (one: the middle)."""
    if n <= 1:
        return [(a + b) / 2.0]
    return [a + (b - a) * i / float(n - 1) for i in range(n)]


def _gaps(length, spacing):
    """How many gaps Revit's Maximum Spacing layout puts in `length`."""
    if length <= 1e-6 or spacing <= 0:
        return 0
    return int(math.ceil(length / spacing - 1e-6))


class Frame(object):
    """The footing's frame: turns (x, y, z) in mm into model points."""

    # --- construction ---
    def __init__(self, centre, ux, size_x, size_y, depth):
        self.centre = centre                    # XYZ: plan centre, at the underside
        self.ux = DB.XYZ(ux.X, ux.Y, 0).Normalize()
        self.uy = DB.XYZ.BasisZ.CrossProduct(self.ux)     # to the left
        self.size_x = size_x                    # mm, along x
        self.size_y = size_y                    # mm, across
        self.depth = depth                      # mm

    # --- public methods ---
    def p(self, x, y, z):
        return self.centre + self.ux * _ft(x) + self.uy * _ft(y) + DB.XYZ.BasisZ * _ft(z)

    def v(self, x, y, z=0.0):
        return (self.ux * x + self.uy * y + DB.XYZ.BasisZ * z).Normalize()


# ── CORE LOGIC: the layout, no Revit ────────────────────────────────────────

def layout_names(kind=None):
    """[(key, name)] of the layouts (those for `kind` when given)."""
    return [(k, n) for k, n, s, _d in LAYOUTS if kind is None or s == kind]


def layout_info(key):
    """(name, kind, defaults) of a layout; the first one when unknown."""
    for k, n, s, d in LAYOUTS:
        if k == key:
            return n, s, d
    return LAYOUTS[0][1], LAYOUTS[0][2], LAYOUTS[0][3]


def _positions(mode, span, spacing, n):
    """Where the bars of one mat sit across `span` (mm, first to last bar
    centre): a fixed number, or Revit's maximum spacing (the fewest gaps
    that keep every gap within the spacing)."""
    if span <= 1e-6:
        return [0.0]
    if mode == u"number":
        n = max(int(n), 1)
    else:
        n = _gaps(span, spacing) + 1
    return _spread(-span / 2.0, span / 2.0, n)


def layout(o):
    """Where every bar goes, in the footing's frame (mm). See numbers() for o.

    Returns a dict with the footing's size ("X", "Y", "D") and "mats": a list
    of {"id" ("bx", "by", "tx", "ty"), "dir" ("x" or "y"), "face" ("b" or
    "t"), "z" (centreline height), "a", "b" (the bar's two ends along its
    own direction), "pos" (the bars' positions across), "mode", "spacing",
    "number", "hook" (turned up or down at both ends, or None), "dm"}.
    """
    X, Y, D = o["X"], o["Y"], o["D"]
    c, cb, ct = o["cover_side"], o["cover_bottom"], o["cover_top"]
    on = {}
    for face, d in MATS:
        on[face + d] = bool(o.get(face + d + "_on")) and o.get(face + d + "_dm", 0.0) > 0

    # --- heights: the first-named direction is the outer layer of its face ---
    z = {}
    for face in (u"b", u"t"):
        first = o["bottom_first"] if face == u"b" else o["top_first"]
        order = [first, u"y" if first == u"x" else u"x"]
        cursor = cb if face == u"b" else ct
        for d in order:
            key = face + d
            if not on[key]:
                continue
            dm = o[key + "_dm"]
            z[key] = cursor + dm / 2.0 if face == u"b" else D - cursor - dm / 2.0
            cursor += dm

    mats = []
    for face, d in MATS:
        key = face + d
        if not on[key]:
            continue
        dm = o[key + "_dm"]
        other = u"y" if d == u"x" else u"x"
        own_len = X if d == u"x" else Y
        across = Y if d == u"x" else X
        cross_dm = o.get(face + other + "_dm", 0.0) if on[face + other] else 0.0
        hooked = bool(o.get("hook")) and o["hook_on"]
        # the bar's ends: centreline a cover and half a bar in, so a hook turned
        # up at the end stays inside the cover
        a = -own_len / 2.0 + c + dm / 2.0
        b = own_len / 2.0 - c - dm / 2.0
        # the bars across it: the outermost bar's outer face sits at the cover,
        # clear of the crossing bars' hooks
        edge = across / 2.0 - c - (cross_dm if hooked else 0.0) - dm / 2.0
        mats.append({"id": key, "dir": d, "face": face, "z": z[key], "a": a, "b": b,
                     "pos": _positions(o[key + "_mode"], 2 * edge, o[key + "_sp"], o[key + "_n"]),
                     "mode": o[key + "_mode"], "spacing": o[key + "_sp"], "number": o[key + "_n"],
                     "hook": (u"up" if face == u"b" else u"down") if hooked else None, "dm": dm,
                     "edge": edge})
    return {"X": X, "Y": Y, "D": D, "mats": mats}


def bar_length(plan, o):
    """Rough steel length per mat (m) for the Calculations card: a dict of
    mat id to length. Hooks are taken at their leg length."""
    out = {}
    for m in plan["mats"]:
        leg = (o["hook_leg"] or 12 * m["dm"]) if m["hook"] else 0.0
        each = (m["b"] - m["a"]) + 2 * leg
        out[m["id"]] = len(m["pos"]) * each / 1000.0
    return out


# ── REVIT: reading the footing ──────────────────────────────────────────────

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


def _axis(doc, host):
    """The footing's own x axis: a pad's family X, a strip along its wall."""
    if isinstance(host, DB.WallFoundation):
        wall = doc.GetElement(host.WallId)
        curve = getattr(getattr(wall, "Location", None), "Curve", None)
        if not isinstance(curve, DB.Line):
            raise ValueError(u"Only strip footings under straight walls are supported.")
        d = curve.GetEndPoint(1) - curve.GetEndPoint(0)
        return DB.XYZ(d.X, d.Y, 0).Normalize(), u"strip"
    if isinstance(host, DB.FamilyInstance):
        t = host.GetTotalTransform()
        if abs(t.BasisZ.Z) < 0.999:
            raise ValueError(u"That footing is tilted; only level footings are supported.")
        loc = getattr(host, "Location", None)
        curve = getattr(loc, "Curve", None)
        if isinstance(curve, DB.Line):
            d = curve.GetEndPoint(1) - curve.GetEndPoint(0)
            return DB.XYZ(d.X, d.Y, 0).Normalize(), u"strip"
        return DB.XYZ(t.BasisX.X, t.BasisX.Y, 0).Normalize(), u"pad"
    raise ValueError(u"Pick a concrete pad or strip footing.")


def from_host(doc, host):
    """Read the frame of a level concrete footing: its concrete as cut.
    Returns (frame, kind) with kind "pad" or "strip". Raises ValueError for
    anything else."""
    data = RebarHostData.GetRebarHostData(host)
    if data is None or not data.IsValidHost():
        raise ValueError(u"That element cannot host rebar (is its material concrete?).")
    ux, kind = _axis(doc, host)
    uy = DB.XYZ.BasisZ.CrossProduct(ux)
    pts = []
    for s in _solids(host):
        for e in s.Edges:
            for p in e.Tessellate():
                pts.append(p)
    if not pts:
        raise ValueError(u"That footing has no solid geometry to read its size from.")
    o = pts[0]
    xs = [(p - o).DotProduct(ux) for p in pts]
    ys = [(p - o).DotProduct(uy) for p in pts]
    zs = [p.Z for p in pts]
    cx = (max(xs) + min(xs)) / 2.0
    cy = (max(ys) + min(ys)) / 2.0
    centre = DB.XYZ(o.X, o.Y, min(zs)) + ux * cx + uy * cy
    return (Frame(centre, ux, (max(xs) - min(xs)) * MM, (max(ys) - min(ys)) * MM,
                  (max(zs) - min(zs)) * MM), kind)


# ── REVIT: making the bars ──────────────────────────────────────────────────

def _cover_type(doc, mm):
    for c in DB.FilteredElementCollector(doc).OfClass(RebarCoverType):
        if abs(c.CoverDistance * MM - mm) < 0.01:
            return c
    return RebarCoverType.Create(doc, u"Foundation Rebar Cover {0:g}".format(round(mm, 1)), _ft(mm))


def _set_cover(doc, element, bip, mm):
    p = element.get_Parameter(bip)
    if p is not None and not p.IsReadOnly:
        cover = _cover_type(doc, mm)
        if p.AsElementId() != cover.Id:
            p.Set(cover.Id)


def set_covers(doc, host, o):
    """Give the footing the covers the bars are set out to: Revit keeps
    bars out of a host's cover zone and moves the ones inside it."""
    _set_cover(doc, host, DB.BuiltInParameter.CLEAR_COVER_TOP, o["cover_top"])
    _set_cover(doc, host, DB.BuiltInParameter.CLEAR_COVER_BOTTOM, o["cover_bottom"])
    _set_cover(doc, host, DB.BuiltInParameter.CLEAR_COVER_OTHER, o["cover_side"])


def _shape(doc, test):
    for s in DB.FilteredElementCollector(doc).OfClass(RebarShape):
        try:
            if test(s):
                return s
        except Exception:
            continue
    return None


def _is_straight(s):
    """A one-segment standard shape with no hooks of its own (S)."""
    d = s.GetRebarShapeDefinition()
    return (isinstance(d, DB.Structure.RebarShapeDefinitionBySegments) and d.NumberOfSegments == 1
            and s.RebarStyle == RebarStyle.Standard
            and s.GetDefaultHookAngle(0) == 0 and s.GetDefaultHookAngle(1) == 0)


def _hook_length(rebar, mm):
    """Override Hook Lengths on, every hook's straight leg set to `mm`."""
    rebar.EnableHookLengthOverride(True)
    for ids in rebar.GetOverridableHookParameters():
        for pid in ids:
            for p in rebar.Parameters:
                if p.Id == pid and not p.IsReadOnly:
                    p.Set(_ft(mm))


def _tails(rebar):
    """(start tail, end tail) of a straight bar with hooks: the free end
    of the hook at each end, from the centreline Revit builds."""
    curves = list(rebar.GetCenterlineCurves(False, False, False,
                                            MultiplanarOption.IncludeOnlyPlanarCurves, 0))
    return curves[0].GetEndPoint(0), curves[-1].GetEndPoint(1)


_KEY = System.Guid("6f1d3b52-8a47-4c0e-9b6a-43d5e2c7a143")     # the hidden "S43 Key" parameter (s43_key.py)


def _tag(rebar):
    p = rebar.get_Parameter(_KEY)
    if p is not None and not p.IsReadOnly:
        p.Set(BAR_TAG)


def _bar(doc, host, bar_type, a, b, normal, hook_type, vertical):
    """One straight bar from a to b in the plane held by `normal`. With a
    hook type, each end turns toward `vertical` (+1 up, -1 down): the hook
    orientation Revit needs depends on the bar's direction, so each end is
    tried both ways."""
    curve = DB.Line.CreateBound(a, b)
    straight = (_shape(doc, lambda s: _name(s) == u"S" and _is_straight(s))
                or _shape(doc, _is_straight))

    def make(o0, o1):
        bar = None
        if straight is not None and hook_type is not None:
            try:
                bar = Rebar.CreateFromCurvesAndShape(doc, straight, bar_type, hook_type, hook_type,
                                                     host, normal, _curves([curve]), o0, o1)
            except Exception:
                bar = None
        if bar is None:
            bar = Rebar.CreateFromCurves(doc, RebarStyle.Standard, bar_type, hook_type, hook_type,
                                         host, normal, _curves([curve]), o0, o1, True, True)
        return bar

    L, R = RebarHookOrientation.Left, RebarHookOrientation.Right
    if hook_type is None:
        return make(L, L)
    want = DB.XYZ.BasisZ * vertical
    # try every pairing of orientations until both tails turn the wanted way
    for o0, o1 in ((L, L), (R, R), (L, R), (R, L)):
        bar = make(o0, o1)
        doc.Regenerate()
        t0, t1 = _tails(bar)
        if (t0 - a).DotProduct(want) > 1e-6 and (t1 - b).DotProduct(want) > 1e-6:
            return bar
        doc.Delete(bar.Id)
    raise ValueError(u"Revit would not turn the hooks the wanted way on a bar of this size.")


def _mat(doc, host, frame, m, bar_type, hook_type, o):
    """One mat: a single bar made at the first position and laid out as a
    set across the footing."""
    d = m["dir"]
    pos = m["pos"]
    if d == u"x":
        a = frame.p(m["a"], pos[0], m["z"])
        b = frame.p(m["b"], pos[0], m["z"])
        across = frame.uy
    else:
        a = frame.p(pos[0], m["a"], m["z"])
        b = frame.p(pos[0], m["b"], m["z"])
        across = frame.ux
    # the bar's plane runs along it and up, so a hook at its end turns up or down
    along = (b - a).Normalize()
    normal = DB.XYZ.BasisZ.CrossProduct(along)
    vertical = 1 if m["face"] == u"b" else -1
    bar = _bar(doc, host, bar_type, a, b, normal, hook_type if m["hook"] else None, vertical)
    if m["hook"] and o["hook_leg"] > 0:
        _hook_length(bar, o["hook_leg"])
    n = len(pos)
    span = pos[-1] - pos[0]
    if n > 1:
        # the set is laid out along the bar's normal, so make sure that is `across`
        if normal.DotProduct(across) < 0:
            pass        # a set runs the way the normal points; the first position is then the far one
        acc = bar.GetShapeDrivenAccessor()
        if m["mode"] == u"number":
            acc.SetLayoutAsFixedNumber(n, _ft(span), normal.DotProduct(across) > 0, True, True)
        else:
            acc.SetLayoutAsMaximumSpacing(_ft(m["spacing"]), _ft(span), normal.DotProduct(across) > 0,
                                          True, True)
    _tag(bar)
    return bar


def numbers(opts):
    """The plain numbers layout() needs, from reinforce()'s options (Revit
    types in, diameters in mm out)."""
    o = dict(opts)
    for face, d in MATS:
        key = face + d
        bar = opts.get(key + "_bar")
        o[key + "_dm"] = bar.BarModelDiameter * MM if bar is not None else 0.0
        o[key + "_d"] = bar.BarNominalDiameter * MM if bar is not None else 0.0
    o["hook_on"] = opts.get("hook_type") is not None
    o["hook"] = opts.get("hook_type")
    return o


def reinforce(doc, host, frame, opts):
    """Add the bars to a footing. Needs an open transaction. opts are the
    window's (mm, Revit types); the footing's size comes from `frame`.
    Returns a dict of what was made: {"bx": n, "by": n, "tx": n, "ty": n}."""
    o = numbers(opts)
    o["X"], o["Y"], o["D"] = frame.size_x, frame.size_y, frame.depth
    plan = layout(o)
    set_covers(doc, host, o)
    doc.Regenerate()
    bars = {}
    for m in plan["mats"]:
        bars[m["id"]] = _mat(doc, host, frame, m, opts[m["id"] + "_bar"], opts.get("hook_type"), o)
    doc.Regenerate()
    # counted after the regenerate: Revit settles a set's number then
    return dict((k, b.NumberOfBarPositions) for k, b in bars.items())


def tagged_bars(doc, host):
    """The bars on a footing that this tool made."""
    data = RebarHostData.GetRebarHostData(host)
    out = []
    if data is not None:
        for bar in data.GetRebarsInHost():
            p = bar.get_Parameter(_KEY)
            old = bar.get_Parameter(DB.BuiltInParameter.ALL_MODEL_INSTANCE_COMMENTS)     # made by older versions
            if (p is not None and p.AsString() == BAR_TAG) or (old is not None and old.AsString() == BAR_TAG):
                out.append(bar)
    return out


def remove_bars(doc, host, everything=False):
    """Delete the bars this tool made on a footing (all bars when
    `everything`). Needs an open transaction. Returns how many sets went."""
    if everything:
        data = RebarHostData.GetRebarHostData(host)
        bars = list(data.GetRebarsInHost()) if data is not None else []
    else:
        bars = tagged_bars(doc, host)
    for bar in bars:
        doc.Delete(bar.Id)
    return len(bars)
