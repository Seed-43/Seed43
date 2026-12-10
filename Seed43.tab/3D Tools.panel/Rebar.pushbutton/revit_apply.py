# -*- coding: utf-8 -*-
"""The Revit layer of the Reinforcement window: turns the window's settings
(lib/Snippets/_rebar_spec.py) into the options of the existing tool engines
and runs them on the elements the user picks.

Only the Revit calls live here. A host is wired when it has a function in
APPLY; the others tell the user to use the separate tool until they are.
"""
import json
import os.path as op
import sys

import clr
clr.AddReference("System")

from pyrevit import revit, DB, forms
from Autodesk.Revit.UI.Selection import ObjectType, ISelectionFilter
from Autodesk.Revit.DB.Structure import RebarBarType, RebarHookType, RebarHostData

from Snippets import _dialogs as dlg
from Snippets import _rebar_spec as sp

__all__ = ["apply_host", "wired_hosts", "import_stair", "update_stair"]

# ── CONSTANTS ───────────────────────────────────────────────────────────────

HERE = op.dirname(op.abspath(__file__))
if HERE not in sys.path:
    sys.path.insert(0, HERE)
import extras

# the existing engines live in the Rebar button's tools folder
TOOLS_DIR = op.join(op.dirname(op.abspath(__file__)), u"tools")
MM = 304.8
TITLE = u"Rebar"


# ── HELPERS (private to this file) ──────────────────────────────────────────

def _engine(folder, module):
    """Import an existing tool's engine from its folder."""
    path = op.join(TOOLS_DIR, folder)
    if path not in sys.path:
        sys.path.insert(0, path)
    return __import__(module)


def _name(element):
    return DB.Element.Name.GetValue(element)


def _bar_type(doc, dia):
    """The project bar type of a nominal diameter (mm): an HD type first."""
    best = None
    for b in DB.FilteredElementCollector(doc).OfClass(RebarBarType):
        if abs(b.BarNominalDiameter * MM - dia) < 0.5:
            if best is None or (_name(b).upper().startswith("HD") and not _name(best).upper().startswith("HD")):
                best = b
    if best is None:
        raise ValueError(u"The project has no rebar bar type of diameter {0:g} mm. Use Rebar Settings, Load NZ Rebar Sizes.".format(dia))
    return best


def _hook_type(doc, kind, style=None):
    """The hook type for the window's end detail, None for a straight end."""
    if kind == u"Straight":
        return None
    word = u"180" if u"180" in kind else (u"135" if u"135" in kind else u"90")
    if word == u"180" and style == "Standard":              # the project's own 180 hook first
        for h in DB.FilteredElementCollector(doc).OfClass(RebarHookType):
            if _name(h) == u"Hook - 180 deg.":
                return h
    for h in DB.FilteredElementCollector(doc).OfClass(RebarHookType):
        if word in _name(h) and (style is None or h.Style.ToString() == style):
            return h
    raise ValueError(u"The project has no {0} degree rebar hook type.".format(word))


def _dia(type_text):
    return float(type_text[1:])


class _FootingFilter(ISelectionFilter):
    """Pad and strip footings that can host rebar."""

    def AllowElement(self, element):
        if element.Category is None or element.Category.Id.Value != int(DB.BuiltInCategory.OST_StructuralFoundation):
            return False
        if not isinstance(element, (DB.FamilyInstance, DB.WallFoundation)):
            return False
        data = RebarHostData.GetRebarHostData(element)
        return data is not None and data.IsValidHost()

    def AllowReference(self, reference, position):
        return False


def _pick(prompt, selection_filter):
    uidoc = revit.uidoc
    with forms.WarningBar(title=prompt):
        refs = uidoc.Selection.PickObjects(ObjectType.Element, selection_filter, prompt)
    return [revit.doc.GetElement(r) for r in refs]


# ── PAD ─────────────────────────────────────────────────────────────────────

TARGETS = {}            # host -> ElementIds picked with Pick elements
LAST = []               # the elements the last Apply worked on
_SCHEMA_GUID = "7d3b6a52-4c1e-4f0a-9b52-5e2a1c6d8f01"


def _schema():
    import System
    from Autodesk.Revit.DB.ExtensibleStorage import Schema, SchemaBuilder, AccessLevel
    g = System.Guid(_SCHEMA_GUID)
    sc = Schema.Lookup(g)
    if sc is not None:
        return sc
    b = SchemaBuilder(g)
    b.SetSchemaName("Seed43RebarSettings")
    b.SetVendorId("Seed43")
    b.SetReadAccessLevel(AccessLevel.Public)
    b.SetWriteAccessLevel(AccessLevel.Public)
    b.AddSimpleField("json", System.String)
    return b.Finish()


def stamp(element, host, st):
    """Keep the settings a host was reinforced with on the element itself (needs a transaction)."""
    import System
    from Autodesk.Revit.DB.ExtensibleStorage import Entity
    ent = Entity(_schema())
    ent.Set[System.String]("json", unicode(json.dumps({"host": host, "data": st[host]}, ensure_ascii=False)))
    element.SetEntity(ent)


def read_stamp(element):
    """{"host", "data"} saved on the element by a previous Apply, or None."""
    import System
    try:
        ent = element.GetEntity(_schema())
        if ent is None or not ent.IsValid():
            return None
        return json.loads(ent.Get[System.String]("json"))
    except Exception:
        return None


def _mark_of(doc, element):
    """(Mark, Type Mark) of an element, empty strings when not set."""
    p = element.get_Parameter(DB.BuiltInParameter.ALL_MODEL_MARK)
    mark = (p.AsString() or u"") if p is not None else u""
    t = doc.GetElement(element.GetTypeId())
    q = t.get_Parameter(DB.BuiltInParameter.ALL_MODEL_TYPE_MARK) if t is not None else None
    return mark, ((q.AsString() or u"") if q is not None else u"")


def list_marks(doc):
    """Every Mark and Type Mark value on the elements the tool can reinforce."""
    cats = (DB.BuiltInCategory.OST_Walls, DB.BuiltInCategory.OST_Floors, DB.BuiltInCategory.OST_StructuralFraming,
            DB.BuiltInCategory.OST_StructuralColumns, DB.BuiltInCategory.OST_StructuralFoundation)
    seen = set()
    for c in cats:
        for el in DB.FilteredElementCollector(doc).OfCategory(c).WhereElementIsNotElementType():
            m, t = _mark_of(doc, el)
            seen.update(v for v in (m, t) if v)
    return sorted(seen)


def _targets(st, host, prompt, selection_filter):
    """_pick_targets, once the hidden Seed43 parameters (which mark the bars the tool made) are in the project."""
    import s43_key
    s43_key.ensure(revit.doc)
    return _pick_targets(st, host, prompt, selection_filter)


def _pick_targets(st, host, prompt, selection_filter):
    """The elements Apply works on, by the host's Apply to setting: pick in the model,
    the current selection, or every element with a Mark or Type Mark. Applying again
    replaces the bars the tool made, so this also updates a whole mark."""
    doc, uidoc = revit.doc, revit.uidoc
    g = st[host]["geo"]
    mode = g.get("tmode", u"Pick in model")
    if mode == u"Pick in model":
        els = [doc.GetElement(i) for i in TARGETS.get(host, [])]
        els = [e for e in els if e is not None]
        if not els:
            raise ValueError(u"Pick the elements first: press Pick elements in Apply to, then Apply.")
        LAST[:] = els
        return els
    if mode == u"Current selection":
        els = [doc.GetElement(i) for i in uidoc.Selection.GetElementIds()]
        els = [e for e in els if e is not None and selection_filter.AllowElement(e)]
        if not els:
            raise ValueError(u"Select the {0} elements in the model first (Apply to: Current selection).".format(host))
        LAST[:] = els
        return els
    value = g.get("tmark", u"")
    if not value or value.startswith(u"("):
        raise ValueError(u"Choose a mark in the Mark value list first.")
    out = []
    for el in DB.FilteredElementCollector(doc).WhereElementIsNotElementType():
        if el.Category is None or not selection_filter.AllowElement(el):
            continue
        mark, tmark = _mark_of(doc, el)
        if (mark if mode == u"By Mark" else tmark) == value:
            out.append(el)
    if not out:
        raise ValueError(u"No {0} element has the {1} \"{2}\".".format(
            host, u"Mark" if mode == u"By Mark" else u"Type Mark", value))
    LAST[:] = out
    return out


def _pad_options(doc, st):
    """The Foundation engine's options from the window's Pad settings."""
    g, bx, by, tp = st["Pad"]["geo"], st["Pad"]["bx"], st["Pad"]["by"], st["Pad"]["tp"]
    hook = _hook_type(doc, bx["end"])
    o = {"layout": u"pad_mat", "cover_side": float(g["cs"]), "cover_bottom": float(g["cb"]),
         "cover_top": float(g["ct"]), "hook_type": hook,
         "hook_leg": 0.0 if bx["auto"] else float(bx["hl"]),
         "bottom_first": u"x", "top_first": u"x"}
    mats = (("bx", True, bx, bx["sp"]), ("by", True, by, by["sp"]))
    for key, on, v, spacing in mats:
        o[key + "_on"] = on
        o[key + "_bar"] = _bar_type(doc, _dia(v["type"]))
        o[key + "_mode"] = u"spacing" if v["mode"] == u"Spacing" else u"number"
        o[key + "_sp"] = float(spacing)
        o[key + "_n"] = int(v["qty"])
    for key, spacing in (("tx", tp["sx"]), ("ty", tp["sy"])):
        o[key + "_on"] = bool(tp["on"])
        o[key + "_bar"] = _bar_type(doc, _dia(tp["type"])) if tp["on"] else None
        o[key + "_mode"] = u"spacing"
        o[key + "_sp"] = float(spacing)
        o[key + "_n"] = 1
    return o


def apply_pad(st):
    """Pick pad footings and reinforce each at its own size with the Pad
    settings, replacing the bars this tool made before, then the column
    starter bars and ties of the Pad settings. One undo."""
    doc = revit.doc
    engine = _engine(u"Foundation Rebar", "foundation_engine")
    opts = _pad_options(doc, st)
    hosts = _targets(st, u"Pad", u"Reinforcement, Pad: select the footings to reinforce, then Finish. ESC goes back.", _FootingFilter())
    if not hosts:
        return False
    frames = [(h, engine.from_host(doc, h)[0]) for h in hosts]
    t = DB.Transaction(doc, u"Reinforcement - Pad")
    t.Start()
    try:
        for host, frame in frames:
            engine.remove_bars(doc, host)
            engine.reinforce(doc, host, frame, opts)
            sb = st["Pad"]["sb"]
            mat_dm = _dia(st["Pad"]["bx"]["type"]) + _dia(st["Pad"]["by"]["type"])
            extras.pad_extras(doc, host, frame, st, _bar_type(doc, _dia(sb["type"])),
                              _bar_type(doc, _dia(sb["ttype"])), mat_dm, engine.BAR_TAG)
        t.Commit()
    except Exception:
        if t.HasStarted() and not t.HasEnded():
            t.RollBack()
        raise
    return True



# ── COLUMN ──────────────────────────────────────────────────────────────────

COLUMN_LAYOUT = {u"Rectangular": u"rect_ties", u"Circular": u"round_ties", u"Spiral pile": u"pile_spiral"}
COLUMN_BARS = ("main_bar", "tie_bar", "starter_bar")
COLUMN_HOOKS = ("main_hook", "tie_hook")
NO_HOOK = u"(no hook)"


class _ColumnFilter(ISelectionFilter):
    """Columns, piles and foundations that can host rebar."""

    def AllowElement(self, element):
        if not isinstance(element, DB.FamilyInstance) or element.Category is None:
            return False
        if element.Category.Id.Value not in (int(DB.BuiltInCategory.OST_StructuralColumns),
                                             int(DB.BuiltInCategory.OST_StructuralFoundation),
                                             int(DB.BuiltInCategory.OST_Columns)):
            return False
        data = RebarHostData.GetRebarHostData(element)
        return data is not None and data.IsValidHost()

    def AllowReference(self, reference, position):
        return False


def _by_name(doc, cls, name):
    for e in DB.FilteredElementCollector(doc).OfClass(cls):
        if _name(e) == name:
            return e
    return None


def _layout_defaults(doc, engine, layout):
    """The engine layout's default settings as engine options: numbers as
    floats, bar and hook names as the project's types."""
    o = {}
    for k, v in engine.layout_info(layout)[-1].items():
        if k.endswith("_bar") and isinstance(v, basestring):
            o[k] = _by_name(doc, RebarBarType, v)
        elif k.endswith("_hook") and isinstance(v, basestring):
            o[k] = None if v == NO_HOOK else _by_name(doc, RebarHookType, v)
        elif isinstance(v, basestring):
            try:
                o[k] = float(v)
            except ValueError:
                o[k] = v
        else:
            o[k] = v
    return o


def _column_options(doc, engine, st):
    """The Column engine's options: the layout's defaults, then the window's values over them."""
    g, m, ti, ez, spl = st["Column"]["geo"], st["Column"]["mb"], st["Column"]["ti"], st["Column"]["ez"], m_splice(st)
    layout = COLUMN_LAYOUT[g["shape"]]
    o = _layout_defaults(doc, engine, layout)
    o["layout"] = layout
    o["cover_side"], o["cover_top"], o["cover_bottom"] = float(g["cs"]), float(g["ce"]), float(g["ce"])
    o["main_bar"] = _bar_type(doc, _dia(m["type"]))
    o["main_count"], o["bars_b"], o["bars_h"] = float(m["qty"]), float(m["nx"]), float(m["ny"])
    o["lap"] = float(m["pt"])
    if m["pb"] > 0:
        o["bottom_ext"] = float(m["pb"])
    o["tie_bar"] = _bar_type(doc, _dia(ti["type"]))
    if g["shape"] == u"Rectangular":
        o["tie_hook"] = _hook_type(doc, u"135" if ti["ha"] == u"135°" else u"90")
    o["inner_ties"] = bool(ti["cross"])
    o["turns"] = o.get("turns", 3.0)
    c = sp.ez_cfg(ez)
    o["zone_bottom_len"] = float(c["zB"]) if c["botOn"] else 0.0
    o["zone_bottom_sp"] = float(c["sB"]) if c["botOn"] else float(ti["sp"])
    o["zone_top_len"] = float(c["zT"]) if c["topOn"] else 0.0
    o["zone_top_sp"] = float(c["sT"]) if c["topOn"] else float(ti["sp"])
    o["zone_mid_sp"] = float(ti["sp"])
    o["starters"] = (spl == u"Starter bars") and g["shape"] == u"Rectangular"
    o["starter_bar"] = o["main_bar"]
    return o


def m_splice(st):
    return st["Column"]["mb"]["splice"]


def apply_column(st):
    """Pick columns or piles and reinforce each at its own size with the
    Column settings, replacing the bars this tool made. One undo. Corner
    bars use their own bar type."""
    doc = revit.doc
    engine = _engine(u"Column Rebar", "column_engine")
    opts = _column_options(doc, engine, st)
    hosts = _targets(st, u"Column", u"Reinforcement, Column: select the columns or piles to reinforce, then Finish. ESC goes back.", _ColumnFilter())
    if not hosts:
        return False
    cbar = st["Column"]["cb"]
    orig = None
    if cbar["on"] and st["Column"]["geo"]["shape"] == u"Rectangular":
        orig = extras.column_corners(engine, doc, _bar_type(doc, _dia(cbar["type"])), opts["main_bar"])
    t = DB.Transaction(doc, u"Reinforcement - Column")
    t.Start()
    try:
        for host in hosts:
            engine.remove_bars(doc, host)
            engine.reinforce(doc, host, engine.from_host(doc, host), opts)
        t.Commit()
    except Exception:
        if t.HasStarted() and not t.HasEnded():
            t.RollBack()
        raise
    finally:
        if orig is not None:
            engine._vertical_set = orig
    return True


# ── BEAM ────────────────────────────────────────────────────────────────────

class _BeamFilter(ISelectionFilter):
    """Structural framing that can host rebar."""

    def AllowElement(self, element):
        if not isinstance(element, DB.FamilyInstance) or element.Category is None:
            return False
        if element.Category.Id.Value != int(DB.BuiltInCategory.OST_StructuralFraming):
            return False
        data = RebarHostData.GetRebarHostData(element)
        return data is not None and data.IsValidHost()

    def AllowReference(self, reference, position):
        return False


def _beam_options(doc, engine, st):
    """The Beam engine's options from the window's Beam settings."""
    g, tb, bb, sf, stt = st["Beam"]["geo"], st["Beam"]["tb"], st["Beam"]["bb"], st["Beam"]["sf"], st["Beam"]["st"]
    layout = {u"Closed": u"closed", u"Open U": u"two_u", u"Double": u"multi"}[stt["shape"]]
    links = {u"2": 0, u"4": 1, u"6": 2}[stt["legs"]]
    if layout == u"closed" and links:
        layout = u"links"
    o = _layout_defaults(doc, engine, layout)
    o["layout"] = layout
    o["cover_side"], o["cover_top"], o["cover_bottom"] = float(g["cs"]), float(g["ct"]), float(g["cb"])
    o["end_cover"] = float(g["ce"])
    o["main_bar"] = _bar_type(doc, _dia(bb["type"]))
    o["tie_bar"] = _bar_type(doc, _dia(stt["type"]))
    o["link_bar"] = o["tie_bar"]
    o["top_count"] = int(tb["qm"])
    o["bottom_count"] = int(bb["qty"])
    eff = (g["Hb"] >= 700) if sf["auto"] else sf["on"]
    o["side_count"] = int(sf["q"]) if eff else 0
    o["side_bar"] = _bar_type(doc, _dia(sf["type"]))
    o["link_count"] = links
    if layout != u"two_u":
        o["tie_hook"] = _hook_type(doc, u"135" if stt["ha"] == u"135°" else u"90")
    o["tie_first"] = float(g["ce"])
    o["tie_sp"] = float(stt["s2"])
    o["zone_len"] = float(stt["zl"])
    o["zone_sp"] = float(stt["s1"])
    return o


def apply_beam(st):
    """Pick beams and reinforce each at its own size with the Beam settings,
    replacing the bars this tool made. One undo. Extra layers, the support top
    bars and the anchorage hooks come from extras.py."""
    doc = revit.doc
    engine = _engine(u"Beam Rebar", "beam_engine")
    opts = _beam_options(doc, engine, st)
    hosts = _targets(st, u"Beam", u"Reinforcement, Beam: select the beams to reinforce, then Finish. ESC goes back.", _BeamFilter())
    if not hosts:
        return False
    an = st["Beam"]["an"]
    hook = None if an["how"] == u"Straight" else _hook_type(doc, u"90", "Standard")
    leg = float(an["hl"] if an["how"] == u"Hooked" else an["len"])
    bar_types = {"top": _bar_type(doc, _dia(st["Beam"]["tb"]["type"])),
                 "bottom": _bar_type(doc, _dia(st["Beam"]["bb"]["type"]))}
    t = DB.Transaction(doc, u"Reinforcement - Beam")
    t.Start()
    orig = engine._straight_set
    try:
        for host in hosts:
            engine.remove_bars(doc, host)
            frame = engine.from_host(doc, host)
            engine._straight_set = orig
            extras.beam_patch(engine, doc, hook, leg, frame.origin.Z + frame.depth / 2.0 / MM)
            engine.reinforce(doc, host, frame, opts)
            o = engine.numbers(opts)
            o["W"], o["H"], o["L"] = frame.width, frame.depth, frame.length
            extras.beam_extras(doc, host, frame, st, bar_types, engine.layout(o))
        t.Commit()
    except Exception:
        if t.HasStarted() and not t.HasEnded():
            t.RollBack()
        raise
    finally:
        engine._straight_set = orig
    return True


# ── WALL (the Precast Wall engine) ──────────────────────────────────────────

class _WallFilter(ISelectionFilter):
    """Walls that can host rebar."""

    def AllowElement(self, element):
        if not isinstance(element, DB.Wall):
            return False
        data = RebarHostData.GetRebarHostData(element)
        return data is not None and data.IsValidHost()

    def AllowReference(self, reference, position):
        return False


def _spacing_of(v, length, cover):
    """The spacing to give the engine: typed, or worked out from a quantity."""
    if v["mode"] == u"Spacing":
        return float(v["sp"])
    n = max(2, int(v["qty"]))
    return max(25.0, (length - 2 * cover) / float(n - 1))


def _wall_options(doc, engine, st):
    """The Precast Wall engine's options from the window's Wall settings."""
    g, v, h, ob = st["Wall"]["geo"], st["Wall"]["vb"], st["Wall"]["hb"], st["Wall"]["ob"]
    we, sb = st["Wall"]["we"], st["Wall"]["sb"]
    faces = v["face"] == u"Both faces"
    o = _layout_defaults(doc, engine, u"precast_200" if faces else u"precast_150")
    o["layout"] = u"precast_200" if faces else u"precast_150"
    o["face_cover"] = float(g["cf1"])
    o["edge_cover"] = float(g["ce"])
    o["m_on"] = bool(v["on"] or h["on"])
    o["m_place"] = u"faces" if faces else u"centre"
    o["mv_bar"] = _bar_type(doc, _dia(v["type"]))
    o["mv_hook"] = _hook_type(doc, u"180", "Standard") if v.get("hook") else None
    o["mv_sp"] = _spacing_of(v, g["Lw"], g["ce"])
    o["mh_bar"] = _bar_type(doc, _dia(h["type"]))
    o["mh_sp"] = _spacing_of(h, g["Hw"], g["ce"])
    o["m_gap"] = float(g.get("gap", 40))                # the layers are worked from the centre outward
    o["mh_o1"], o["mh_o2"] = float(h.get("o1", 0)), float(h.get("o2", 0))     # first and last bar from the panel's edges
    o["mv_o1"], o["mv_o2"] = float(v.get("o1", 0)), float(v.get("o2", 0))
    if o["mv_hook"] is not None and v["on"] and h["on"]:
        # the verticals' top U-hooks turn through the horizontals' layer: keep the top horizontal below the hook's arc
        o["mh_o2"] = max(o["mh_o2"], float(g["ce"]) + float(_dia(h["type"])) + 1.5 * float(_dia(v["type"])))
    o["t_on"] = bool(ob["on"])
    o["t_bar"] = _bar_type(doc, _dia(ob["type"]))
    o["t_ext"] = float(ob["ex"])
    o["t_diag"] = ob["dq"] > 0
    o["t_doff"] = float(ob.get("do", 75))               # reentrant bars stand off the opening corner
    o["s_on"] = bool(sb["on"])
    o["s_bar"] = _bar_type(doc, _dia(sb["type"]))
    o["s_sp"] = float(sb["sp"])
    o["s_proj"] = float(sb["lap"])
    o["g_on"] = bool(we["on"])
    o["g_bar"] = _bar_type(doc, _dia(we["type"]))
    o["g_sp"] = float(we["sp"])
    o["g_proj"] = float(we["leg"])
    o["g_orient"] = {u"Auto": u"auto", u"Flat in plan": u"flat", u"Upright": u"up"}.get(we.get("orient", u"Auto"), u"auto")
    return o


def _run_walls(doc, engine, st, hosts):
    """Reinforce the walls with the settings, replacing the bars this tool made and updating its ducts in
    place. One undo."""
    import s43_key
    opts = _wall_options(doc, engine, st)
    frames = [(h, engine.read_wall(doc, h)) for h in hosts]
    s43_key.ensure(doc)                                  # the Seed43 parameters, bound once, outside the transaction
    if st["Wall"]["dd"]["on"]:
        import duct_family
        duct_family.ensure_family(doc, duct_family.COLUMN)      # built and loaded once, outside the transaction
    t = DB.Transaction(doc, u"Reinforcement - Wall")
    t.Start()
    try:
        for host, frame in frames:
            engine.remove_bars(doc, host)
            engine.reinforce(doc, host, frame, opts)
            grid = None
            if opts["m_on"]:                             # cross links sit on the mesh crossings
                ec, mm = opts["edge_cover"], engine.MM
                dv, dh = opts["mv_bar"].BarModelDiameter * mm, opts["mh_bar"].BarModelDiameter * mm
                grid = {"xs": engine._centre_positions(-frame.length / 2.0 + max(ec + dv / 2.0, opts["mv_o1"]),
                                                frame.length / 2.0 - max(ec + dv / 2.0, opts["mv_o2"]), opts["mv_sp"]),
                        "zs": engine._centre_positions(max(ec + dh / 2.0, opts["mh_o1"]),
                                                frame.height - max(ec + dh / 2.0, opts["mh_o2"]), opts["mh_sp"]),
                        "dh": dh}
                o2 = engine.numbers(opts)
                o2["T"] = frame.thickness
                hys = [abs(l["y"]) for l in engine._layers(o2) if l["dir"] == u"h" and l["side"] != u"c"]
                if hys:
                    grid["yh"] = max(hys)                # the horizontal bars' axes, where the links' bends are centred
            extras.wall_extras(doc, host, frame, st, lambda txt: _bar_type(doc, _dia(txt)), engine.BAR_TAG,
                               lambda ha: _hook_type(doc, u"135" if u"135" in ha else u"90", "StirrupTie"), grid)
            extras.remove_ducts(doc, host)               # ducts made before keys existed
            extras.wall_ducts(doc, host, frame, st)
            s43_key.save_settings(host, st)              # what Update works from
        t.Commit()
    except Exception:
        if t.HasStarted() and not t.HasEnded():
            t.RollBack()
        raise


LAST_NOTES = []


def cover_note(st):
    """Words about the PC wall's face cover when the bars do not leave the minimum, or u''. The bars are placed anyway."""
    L = sp.wall_layers(st)
    if L["ok"] or not L["faces"]:
        return u""
    return (u"Face cover is %d mm, under the %d mm minimum: the two mesh layers do not fit in this thickness. "
            u"The bars were placed anyway." % (round(L["cover"]), round(L["minimum"])))


def apply_wall(st):
    """PC wall: pick walls and reinforce each at its own size and openings with the
    Wall settings, replacing the bars this tool made. One undo. Cross links, fabric and
    stiffeners come from extras.py; the openings come from the model."""
    doc = revit.doc
    engine = _engine(u"Precast Wall Rebar", "precast_engine")
    hosts = _targets(st, u"Wall", u"Reinforcement, Wall: select the walls to reinforce, then Finish. ESC goes back.", _WallFilter())
    if not hosts:
        return False
    _run_walls(doc, engine, st, hosts)
    del LAST_NOTES[:]
    note = cover_note(st)
    if note:
        LAST_NOTES.append(note)
    return True


def update_walls(doc, hosts):
    """Rebuild walls from the settings saved on them by their last Apply, with no window. Returns
    (updated count, [walls with no saved settings])."""
    import s43_key
    engine = _engine(u"Precast Wall Rebar", "precast_engine")
    groups, missing = [], []
    for h in hosts:
        st = s43_key.load_settings(h)
        if st is None:
            missing.append(h)
            continue
        for grp in groups:                               # walls sharing identical settings go together
            if grp[0] == st:
                grp[1].append(h)
                break
        else:
            groups.append((st, [h]))
    done = 0
    del LAST_NOTES[:]
    for st, els in groups:
        _run_walls(doc, engine, st, els)
        done += len(els)
        note = cover_note(st)
        if note and note not in LAST_NOTES:
            LAST_NOTES.append(note)
    return done, missing


class _StairsFilter(ISelectionFilter):
    """Stairs only."""

    def AllowElement(self, element):
        from Autodesk.Revit.DB.Architecture import Stairs
        return isinstance(element, Stairs)

    def AllowReference(self, reference, position):
        return False


class _AnyStairsFilter(ISelectionFilter):
    """Stairs (or a run, landing or support of one) in this model or in a
    linked model."""

    def AllowElement(self, element):
        return (isinstance(element, DB.RevitLinkInstance)
                or _stairs_of(element) is not None)

    def AllowReference(self, reference, position):
        element = revit.doc.GetElement(reference.ElementId)
        if reference.LinkedElementId == DB.ElementId.InvalidElementId:
            return _stairs_of(element) is not None
        if not isinstance(element, DB.RevitLinkInstance):
            return False
        ldoc = element.GetLinkDocument()
        return ldoc is not None and _stairs_of(
            ldoc.GetElement(reference.LinkedElementId)) is not None


def _stairs_of(element):
    """The Stairs element for a Stairs, or for one of its runs, landings or
    supports; None for anything else."""
    from Autodesk.Revit.DB.Architecture import Stairs
    if isinstance(element, Stairs):
        return element
    getter = getattr(element, "GetStairs", None)
    if getter is not None:
        try:
            found = getter()
            return found if isinstance(found, Stairs) else None
        except Exception:
            return None
    return None


def read_stair_setout(host_doc, link, stairs):
    """The setout of one straight-run stair as the Stair settings, in the
    host model's levels.

    `link` is the RevitLinkInstance the stair is in (None for a stair in the
    host itself). Returns (values, notes); raises ValueError for a stair that
    is not one straight run.
    """
    ldoc = stairs.Document
    xf = link.GetTotalTransform() if link is not None else DB.Transform.Identity
    runs = [ldoc.GetElement(i) for i in stairs.GetStairsRuns()]
    if len(runs) != 1:
        raise ValueError(u"Pick a stair with one straight run (this one has %d)." % len(runs))
    run = runs[0]
    path = list(run.GetStairsPath())
    if len(path) != 1 or not isinstance(path[0], DB.Line):
        raise ValueError(u"Pick a stair with one straight run.")
    a, b = path[0].GetEndPoint(0), path[0].GetEndPoint(1)
    run_length = DB.XYZ(b.X - a.X, b.Y - a.Y, 0).GetLength()
    direction = DB.XYZ(b.X - a.X, b.Y - a.Y, 0).Normalize()
    notes = []
    values = {"steps": int(stairs.ActualRisersNumber),
              "riser": round(stairs.ActualRiserHeight * MM, 1),
              "going": round(stairs.ActualTreadDepth * MM, 1),
              "width": round(run.ActualRunWidth * MM)}
    run_type = ldoc.GetElement(run.GetTypeId())
    waist = getattr(run_type, "StructuralDepth", 0.0) * MM
    if waist > 0:
        values["waist"] = round(waist)
    else:
        notes.append(u"no waist on that stair (its run is not monolithic), waist left as it was")
    # the top landing: how far it runs past the end of the run, and how thick
    past, thick = 0.0, 0.0
    for lid in stairs.GetStairsLandings():
        lnd = ldoc.GetElement(lid)
        thick = max(thick, lnd.Thickness * MM)
        for c in lnd.GetFootprintBoundary():
            for pt in (c.GetEndPoint(0), c.GetEndPoint(1)):
                along = DB.XYZ(pt.X - a.X, pt.Y - a.Y, 0).DotProduct(direction)
                past = max(past, along - run_length)
    if thick > 0:
        values["landing"] = round(thick)
        values["tl"] = round(past * MM)
    else:
        values["tl"] = 0
    # where it sits: top elevation in the host, against the nearest host level
    base_level = ldoc.GetElement(stairs.get_Parameter(DB.BuiltInParameter.STAIRS_BASE_LEVEL_PARAM).AsElementId())
    offset = stairs.get_Parameter(DB.BuiltInParameter.STAIRS_BASE_OFFSET)
    base_z = base_level.ProjectElevation + (offset.AsDouble() if offset is not None else 0.0)
    top_z = xf.OfPoint(DB.XYZ(0, 0, base_z + stairs.Height)).Z
    levels = list(DB.FilteredElementCollector(host_doc).OfClass(DB.Level))
    if levels:
        near = min(levels, key=lambda l: abs(l.ProjectElevation - top_z))
        values["level"] = DB.Element.Name.GetValue(near)
        values["work"] = u"Top"
        values["rl"] = round((top_z - near.ProjectElevation) * MM, 1)
    notes.insert(0, u"%d risers of %g, going %g, width %g" % (values["steps"], values["riser"],
                                                              values["going"], values["width"]))
    return values, notes


def import_stair():
    """Click a stair, in this model or in a linked one, and read its setout.
    Returns (values, notes); the picked stair is left alone."""
    doc, uidoc = revit.doc, revit.uidoc
    with forms.WarningBar(title=u"Rebar, Stair: click a stair, in this model or a linked one, to copy its setout. ESC goes back."):
        ref = uidoc.Selection.PickObject(ObjectType.PointOnElement, _AnyStairsFilter(),
                                         u"Click a stair to copy")
    element = doc.GetElement(ref.ElementId)
    if ref.LinkedElementId != DB.ElementId.InvalidElementId:
        link = element
        stairs = _stairs_of(link.GetLinkDocument().GetElement(ref.LinkedElementId))
    else:
        link, stairs = None, _stairs_of(element)
    return read_stair_setout(doc, link, stairs)


def _stair_hook(doc, kind):
    """The hook type for the window's choice, None for no hook."""
    if kind == u"No hook":
        return None
    word = kind[:3] if kind[:3] in (u"180", u"135") else u"90"
    for h in DB.FilteredElementCollector(doc).OfClass(RebarHookType):
        if word in _name(h):
            return h
    raise ValueError(u"The project has no {0} degree rebar hook type.".format(word))


def _stair_options(doc, st):
    """The stair rebar engine's options from the window's Stair settings."""
    sg = st["Stair"]
    mb, ac, ms, cv, ft = sg["mb"], sg["ac"], sg["ms"], sg["cv"], sg["ft"]
    return {"layout": u"hooked", "main_on": bool(mb["on"]),
            "main_bar": _bar_type(doc, _dia(mb["type"])), "main_spacing": float(mb["sp"]),
            "main_hook": _stair_hook(doc, mb["hook"]), "lap": float(mb["lap"]),
            "cover_top": float(cv["ct"]), "cover_soffit": float(cv["cs"]),
            "corner_clear": float(cv["cc"]), "cover_side": float(cv["cside"]),
            "cover_bottom": float(cv["cb"]), "cover_end": float(cv["ce"]),
            "dist_bar": _bar_type(doc, _dia(ac["type"])) if ac["on"] else None,
            "dist_spacing": float(ac["sp"]),
            "mesh_bar": _bar_type(doc, _dia(ms["type"])) if ms["on"] else None,
            "mesh_spacing": float(ms["sp"]),
            "footing": True if ft["on"] else None,
            "footing_size": (float(ft["w"]), float(ft["d"])) if ft["on"] else None}


FOOTING_ONLY = u"Make the stair and footing, no bars"


def _footing_options(st):
    """The options when only the concrete is wanted: the footing size, and no
    bars (so no bar types are needed or looked up)."""
    ft = st["Stair"]["ft"]
    return {"footing": True if ft["on"] else None,
            "footing_size": (float(ft["w"]), float(ft["d"])) if ft["on"] else None}


def _stair_ensure_fill(fill_family, doc, size):
    """Load the footing and fill families before the transactions start."""
    if size is None:
        return
    for name in (fill_family.FOOTING, fill_family.FAMILY):
        fill_family.ensure_family(doc, name)


def _stair_footing_fill(engine, fill_family, rebar_engine, doc, stairs, frame, level, size, old=()):
    """The Stair Footing and the fill under a stair (needs an open
    transaction); a Stair Footing already there is moved and resized."""
    old = list(old)
    for f in old:
        rebar_engine.remove_bars_on(doc, f)
    mine = [f for f in old if fill_family.is_footing(f)]
    keep = mine[0] if mine else None
    mat = engine.stair_material(doc, stairs)
    fill_family.place_footing(doc, frame, level, size, mat, keep)
    fill_family.place(doc, stairs, frame, level, size[0], mat, None, footing_depth=size[1])
    for f in old:
        if f is not keep:
            doc.Delete(f.Id)


def _pick_point(prompt):
    """A point: on the work plane in a plan, or on a model face elsewhere."""
    doc, uidoc = revit.doc, revit.uidoc
    if isinstance(doc.ActiveView, DB.ViewPlan):
        return uidoc.Selection.PickPoint(prompt)
    return uidoc.Selection.PickObject(ObjectType.PointOnElement, prompt).GlobalPoint


class _AnyPickFilter(ISelectionFilter):
    """Anything can be picked: the edge may be on any element, in this model
    or a linked one."""

    def AllowElement(self, element):
        return True

    def AllowReference(self, reference, position):
        return True


def align_direction(direction, a, b):
    """The edge a-b as a plan direction, turned to point the same way as
    `direction` (the P1 to P2 direction it replaces)."""
    d = DB.XYZ(b.X - a.X, b.Y - a.Y, 0)
    if d.GetLength() < 1e-3:
        raise ValueError(u"That edge is vertical in plan, pick another.")
    d = d.Normalize()
    if d.X * direction.X + d.Y * direction.Y < 0:
        d = DB.XYZ(-d.X, -d.Y, 0)
    return d


def _align_to_line(direction):
    """Optionally turn the stair parallel to a picked line, edge or grid, in
    this model or a link. ESC skips and keeps `direction`."""
    from Autodesk.Revit.Exceptions import OperationCanceledException
    from Snippets import _ref_lines
    doc, uidoc = revit.doc, revit.uidoc
    try:
        ref = uidoc.Selection.PickObject(ObjectType.PointOnElement, _AnyPickFilter(),
                                         u"Click a line to align to, or ESC to skip")
    except OperationCanceledException:
        return direction
    a, b, straight = _ref_lines.read_ref_line(doc, ref)
    if not straight:
        raise ValueError(u"That is not a straight edge or line. Pick an edge, a grid or a line.")
    return align_direction(direction, a, b)


def _find_level(doc, name):
    for lv in DB.FilteredElementCollector(doc).OfClass(DB.Level):
        if _name(lv) == name:
            return lv
    raise ValueError(u"Choose the level in Stair / Level (the model has no level named '{0}').".format(name))


def apply_stair(st):
    """Make the stair, the stair and its bars, or the bars on a stair already
    in the model, from the Stair settings. One undo group."""
    from Snippets import _stair_calc as sc
    doc, uidoc = revit.doc, revit.uidoc
    engine = _engine(u"Concrete Stair", "stair_engine")
    rebar_engine = _engine(u"Concrete Stair", "rebar_engine")
    fill_family = _engine(u"Concrete Stair", "fill_family")
    sg = st["Stair"]
    g = sg["geo"]
    act = g["act"]
    only = act == u"Make the stair only"
    no_bars = act == FOOTING_ONLY
    existing = act.startswith(u"Reinforce")
    opts = None if only else (_footing_options(st) if no_bars else _stair_options(doc, st))

    # --- bars on a stair already in the model ---
    if existing:
        with forms.WarningBar(title=u"Rebar, Stair: select the stair to reinforce. ESC goes back."):
            ref = uidoc.Selection.PickObject(ObjectType.Element, _StairsFilter(),
                                             u"Select the stair to reinforce")
        stairs = doc.GetElement(ref)
        frame, level = rebar_engine.from_stairs(doc, stairs)
        need = rebar_engine.min_waist(rebar_engine.numbers(opts))
        if frame.s["waist"] < need - 0.5:
            raise ValueError(u"This stair's slope (SD) is {0:g}, but these bars need {1:g}. Make the stair "
                             u"again with a thicker waist, then reinforce it.".format(round(frame.s["waist"], 1), need))
        _stair_ensure_fill(fill_family, doc, opts["footing_size"])
        t = DB.Transaction(doc, u"Rebar - Stair bars")
        t.Start()
        try:
            if opts["footing"] is not None:
                _stair_footing_fill(engine, fill_family, rebar_engine, doc, stairs, frame, level,
                                    opts["footing_size"], rebar_engine.find_footings(doc, stairs))
            rebar_engine.reinforce(doc, stairs, frame, level, opts)
            t.Commit()
        except Exception:
            if t.HasStarted() and not t.HasEnded():
                t.RollBack()
            raise
        return True

    # --- the stair (and its bars) ---
    level = _find_level(doc, g["level"])
    waist = float(g["waist"])
    if opts is not None:
        waist = waist if no_bars else max(waist, rebar_engine.min_waist(rebar_engine.numbers(opts)))
    rise = g["steps"] * float(g["riser"])
    tl = float(g["tl"]) if g["tl"] > 0 else None
    sizes = engine.plan(rise, float(g["riser"]), float(g["going"]), waist, float(g["landing"]),
                        int(g["steps"]), tl)
    size = None if opts is None else opts["footing_size"]
    _stair_ensure_fill(fill_family, doc, size)
    width = float(g["width"])
    bar1 = u"Rebar, Stair: click P1, the foot of the FIRST riser on the stair centreline. ESC goes back."
    bar2 = u"Rebar, Stair: click P2, any point further UP the stair, to set its direction. ESC goes back."
    with forms.WarningBar(title=bar1) as bar:
        p1 = _pick_point(bar1)
        bar.message_tb.Text = bar2
        p2 = _pick_point(bar2)
        direction = DB.XYZ(p2.X - p1.X, p2.Y - p1.Y, 0)
        if direction.GetLength() < 1e-3:
            raise ValueError(u"P2 must be away from P1 in plan.")
        bar.message_tb.Text = (u"Rebar, Stair: click a line, edge or grid to turn the stair parallel to it, "
                               u"or press ESC to keep the P1 to P2 direction.")
        direction = _align_to_line(direction)
    # the level: the window's, or the tread the user points at
    work, rl = g["work"], float(g["rl"])
    window_choice = u"Use the level in the window (%s, %s, RL %g mm)" % (g["level"], work, rl)
    pick_choice = u"Pick the bottom tread level"
    chosen = forms.CommandSwitchWindow.show([window_choice, pick_choice],
                                            message=u"Where does the stair sit in height?")
    if not chosen:
        return False
    if chosen == pick_choice:
        with forms.WarningBar(title=u"Rebar, Stair: click the surface of the BOTTOM tread (the first step), in this "
                                    u"model or a link. ESC goes back."):
            pz = revit.uidoc.Selection.PickObject(ObjectType.PointOnElement, _AnyPickFilter(),
                                                  u"Click the bottom tread").GlobalPoint.Z
        work, rl = u"Top of tread 1", (pz - level.ProjectElevation) * MM
    if work == u"Top":
        top_offset = rl
        base_offset = top_offset - rise
    elif work == u"Top of tread 1":
        base_offset = rl - float(g["riser"])                    # tread 1 sits one riser above the foot
        top_offset = base_offset + rise
    else:
        base_offset = rl
        top_offset = base_offset + rise
    group = DB.TransactionGroup(doc, u"Rebar - Stair")
    group.Start()
    try:
        t = DB.Transaction(doc, u"Rebar - Stair type")
        t.Start()
        stair_type = engine.ensure_type(doc, float(g["riser"]), float(g["going"]), waist, float(g["landing"]))
        t.Commit()
        stairs = engine.build(doc, stair_type, level, base_offset, level, top_offset, p1, direction,
                              width, sizes)
        if not g["rails"]:
            t = DB.Transaction(doc, u"Rebar - Stair railings")
            t.Start()
            engine.remove_railings(doc, stairs)
            t.Commit()
        if opts is not None:
            foot = DB.XYZ(p1.X, p1.Y, level.ProjectElevation + base_offset / MM)
            frame = rebar_engine.Frame(foot, direction, sizes, width)
            t = DB.Transaction(doc, u"Rebar - Stair footing and bars")
            t.Start()
            if size is not None:
                _stair_footing_fill(engine, fill_family, rebar_engine, doc, stairs, frame, level, size)
            if not no_bars:
                rebar_engine.reinforce(doc, stairs, frame, level, opts)
            t.Commit()
        group.Assimilate()
    except Exception:
        if group.HasStarted() and not group.HasEnded():
            group.RollBack()
        raise
    return True


def update_stair(st):
    """Remake the selected stair(s) from the Stair settings, in place.

    Each keeps its position: the foot of its first riser, its direction, its
    level and the height of its base. The sizes, footing and bars come from
    the window; "Make the stair only" leaves the footing and bars out. The
    old stair goes and the new one is selected. One undo group.
    """
    from Autodesk.Revit.DB.Architecture import Stairs
    doc, uidoc = revit.doc, revit.uidoc
    engine = _engine(u"Concrete Stair", "stair_engine")
    rebar_engine = _engine(u"Concrete Stair", "rebar_engine")
    fill_family = _engine(u"Concrete Stair", "fill_family")
    g = st["Stair"]["geo"]
    no_bars = g["act"] == FOOTING_ONLY
    opts = None if g["act"] == u"Make the stair only" else (_footing_options(st) if no_bars else _stair_options(doc, st))

    chosen = [doc.GetElement(i) for i in uidoc.Selection.GetElementIds()]
    chosen = [e for e in chosen if isinstance(e, Stairs)]
    if not chosen:
        with forms.WarningBar(title=u"Rebar, Stair: select the stair to update. ESC goes back."):
            ref = uidoc.Selection.PickObject(ObjectType.Element, _StairsFilter(), u"Select the stair to update")
        chosen = [doc.GetElement(ref)]

    waist = float(g["waist"])
    if opts is not None:
        waist = waist if no_bars else max(waist, rebar_engine.min_waist(rebar_engine.numbers(opts)))
    riser, going, width = float(g["riser"]), float(g["going"]), float(g["width"])
    rise = g["steps"] * riser
    tl = float(g["tl"]) if g["tl"] > 0 else None
    sizes = engine.plan(rise, riser, going, waist, float(g["landing"]), int(g["steps"]), tl)
    size = None if opts is None else opts["footing_size"]
    _stair_ensure_fill(fill_family, doc, size)

    made, skipped = [], []
    group = DB.TransactionGroup(doc, u"Rebar - Update stair")
    group.Start()
    try:
        t = DB.Transaction(doc, u"Rebar - Stair type")
        t.Start()
        stair_type = engine.ensure_type(doc, riser, going, waist, float(g["landing"]))
        t.Commit()
        for old in chosen:
            try:
                frame_old, level = rebar_engine.from_stairs(doc, old)
            except ValueError as err:
                skipped.append(u"%s: %s" % (old.Id, err))
                continue
            offset = old.get_Parameter(DB.BuiltInParameter.STAIRS_BASE_OFFSET)
            base_offset = (offset.AsDouble() if offset is not None else 0.0) * MM
            top_offset = base_offset + rise
            foot, direction = frame_old.foot, frame_old.d
            t = DB.Transaction(doc, u"Rebar - Remove old stair")
            t.Start()
            rebar_engine.remove_footings(doc, old)          # the footing under it, and the bars go with the stair
            doc.Delete(old.Id)
            t.Commit()
            new = engine.build(doc, stair_type, level, base_offset, level, top_offset, foot, direction, width, sizes)
            if not g["rails"]:
                t = DB.Transaction(doc, u"Rebar - Stair railings")
                t.Start()
                engine.remove_railings(doc, new)
                t.Commit()
            if opts is not None:
                frame = rebar_engine.Frame(DB.XYZ(foot.X, foot.Y, level.ProjectElevation + base_offset / MM),
                                           direction, sizes, width)
                t = DB.Transaction(doc, u"Rebar - Stair footing and bars")
                t.Start()
                if size is not None:
                    _stair_footing_fill(engine, fill_family, rebar_engine, doc, new, frame, level, size)
                if not no_bars:
                    rebar_engine.reinforce(doc, new, frame, level, opts)
                t.Commit()
            made.append(new)
        if not made:
            group.RollBack()
            raise ValueError(u"Nothing was updated. " + u"; ".join(skipped))
        group.Assimilate()
    except Exception:
        if group.HasStarted() and not group.HasEnded():
            group.RollBack()
        raise
    from System.Collections.Generic import List
    ids = List[DB.ElementId]()
    for s in made:
        ids.Add(s.Id)
    uidoc.Selection.SetElementIds(ids)
    if skipped:
        dlg.message(u"Updated %d stair(s). Skipped: %s" % (len(made), u"; ".join(skipped)), title=TITLE)
    return True


# ── NIB / IN-SITU WALL ──────────────────────────────────────────────────────

def apply_nib(st):
    """Pick in-situ or nib walls and reinforce each at its own size with the
    Nib settings, replacing the bars this tool made. One undo."""
    from Snippets import _wall_rebar as wr
    doc = revit.doc
    hosts = _targets(st, u"Nib", u"Reinforcement, Nib / In-situ Wall: select the walls to reinforce, then Finish. ESC goes back.", _WallFilter())
    if not hosts:
        return False
    frames = [(h, wr.read_wall(doc, h)) for h in hosts]
    bar_for = lambda txt: _bar_type(doc, _dia(txt))
    import copy
    for _h, frame in frames:                            # a missing bar type stops here, before any change
        st2 = copy.deepcopy(st)
        st2["Nib"]["geo"]["Hw"] = frame.height
        sg = sp.nib_effective(st2)["Nib"]
        for key in ("vb", "hb", "tp", "fe"):
            if key in ("vb", "hb") or sg[key]["on"]:
                bar_for(sg[key]["type"])
    t = DB.Transaction(doc, u"Reinforcement - Nib Wall")
    t.Start()
    try:
        for host, frame in frames:
            wr.remove_bars(doc, host, extras.NIB_TAG)
            extras.reinforce_nib(doc, host, frame, st, bar_for)
        t.Commit()
    except Exception:
        if t.HasStarted() and not t.HasEnded():
            t.RollBack()
        raise
    return True


# ── BLOCK WALL (the Block Wall engine) ──────────────────────────────────────

def _block_options(doc, engine, st):
    """The Block Wall engine's options from the window's Block settings."""
    vb, hb, lt, el, cn = st["Block"]["vb"], st["Block"]["hb"], st["Block"]["lt"], st["Block"]["el"], st["Block"]["cn"]
    o = _layout_defaults(doc, engine, u"block_800")
    o["layout"] = u"block_800"
    o["v_on"] = bool(vb["on"])
    o["v_bar"] = _bar_type(doc, _dia(vb["type"]))
    o["v_sp"], o["v_end"], o["v_below"], o["v_top"] = float(vb["sp"]), float(vb["end"]), float(vb["below"]), float(vb["top"])
    o["jamb_off"], o["v_head"] = float(vb["jamb"]), float(vb["head"])
    o["h_on"] = bool(hb["on"])
    o["h_bar"] = _bar_type(doc, _dia(hb["type"]))
    o["h_count"], o["h_every"], o["h_top"], o["h_end"] = float(hb["count"]), float(hb["every"]), bool(hb["top"]), float(hb["end"])
    o["l_on"] = bool(lt["on"])
    o["l_bar"] = _bar_type(doc, _dia(lt["type"]))
    o["l_count"], o["l_bearing"], o["l_gap"], o["l_head"] = float(lt["count"]), float(lt["bearing"]), float(lt["gap"]), float(lt["head"])
    o["l_sill"], o["l_link"] = bool(lt["sill"]), bool(lt["link"])
    o["lk_bar"] = _bar_type(doc, _dia(lt["ltype"]))
    o["lk_sp"] = float(lt["lsp"])
    o["e_on"] = bool(el["on"])
    o["e_bar"] = _bar_type(doc, _dia(el["type"]))
    o["e_gap"], o["e_sp"] = float(el["gap"]), float(el["sp"])
    o["c_on"], o["c_leg"] = bool(cn["on"]), float(cn["leg"])
    return o


def apply_block(st):
    """Pick block walls and reinforce each at its own size, openings and
    joins with the Block settings, replacing the bars this tool made. One undo."""
    doc = revit.doc
    engine = _engine(u"Block Wall Rebar", "block_engine")
    opts = _block_options(doc, engine, st)
    hosts = _targets(st, u"Block", u"Reinforcement, Block Wall: select the walls to reinforce, then Finish. ESC goes back.", _WallFilter())
    if not hosts:
        return False
    frames = [(h, engine.read_wall(doc, h)) for h in hosts]
    t = DB.Transaction(doc, u"Reinforcement - Block Wall")
    t.Start()
    try:
        for host, frame in frames:
            engine.remove_bars(doc, host)
            engine.reinforce(doc, host, frame, opts)
        t.Commit()
    except Exception:
        if t.HasStarted() and not t.HasEnded():
            t.RollBack()
        raise
    return True


# ── SLAB ────────────────────────────────────────────────────────────────────

class _SlabFilter(ISelectionFilter):
    """Floors that can host rebar."""

    def AllowElement(self, element):
        if not isinstance(element, DB.Floor):
            return False
        data = RebarHostData.GetRebarHostData(element)
        return data is not None and data.IsValidHost()

    def AllowReference(self, reference, position):
        return False


def apply_slab(st):
    """Pick slabs and reinforce each over its own box (model axes) with the
    Slab settings, replacing the bars this tool made. One undo. The openings
    are the ones typed in the window, measured from the slab's lowest corner."""
    from Snippets import _wall_rebar as wr
    doc = revit.doc
    hosts = _targets(st, u"Slab", u"Reinforcement, Slab: select the slabs to reinforce, then Finish. ESC goes back.", _SlabFilter())
    if not hosts:
        return False
    frames = [(h, extras.read_slab(doc, h)) for h in hosts]
    bar_for = lambda txt: _bar_type(doc, _dia(txt))
    for key in ("bm", "tm", "eb", "su", "ob"):
        if key == "bm" or st["Slab"][key]["on"]:
            bar_for(st["Slab"][key]["type"])            # a missing bar type stops here, before any change
    t = DB.Transaction(doc, u"Reinforcement - Slab")
    t.Start()
    try:
        for host, frame in frames:
            wr.remove_bars(doc, host, extras.SLAB_TAG)
            extras.reinforce_slab(doc, host, frame, st, bar_for)
        t.Commit()
    except Exception:
        if t.HasStarted() and not t.HasEnded():
            t.RollBack()
        raise
    return True


# ── PUBLIC ──────────────────────────────────────────────────────────────────

APPLY = {u"Pad": apply_pad, u"Column": apply_column, u"Beam": apply_beam, u"Wall": apply_wall, u"Block": apply_block, u"Nib": apply_nib, u"Slab": apply_slab, u"Stair": apply_stair}


def wired_hosts():
    return sorted(APPLY.keys())


class _FloorFilter(ISelectionFilter):
    def AllowElement(self, element):
        return isinstance(element, DB.Floor)

    def AllowReference(self, reference, position):
        return False


def _geometry(host, element):
    """(rows for the Openings table, size values) read from a wall or slab."""
    from Snippets import _wall_rebar as wr
    doc = revit.doc
    if host == u"Slab":
        fr = extras.read_slab(doc, element)
        hp = extras.slab_hole_polys(element, fr)
        rows = []
        for x, y, w, h in extras.slab_cutouts(element, fr):
            row = {"x": int(round(x)), "y": int(round(y)), "w": int(round(w)), "h": int(round(h))}
            if (x, y, w, h) in hp:
                row["poly"] = wr.simplify(hp[(x, y, w, h)])
            rows.append(row)
        try:
            poly = extras.slab_outline(element, fr)
        except Exception:
            poly = None
        return rows, {"A": int(round(fr.A)), "Bs": int(round(fr.B)), "t": int(round(fr.t)),
                      "shape": wr.simplify(poly) if poly else None}
    fr = wr.read_wall(doc, element)
    rows = []
    hp = wr.hole_polys(doc, element, fr)
    for x0, x1, z0, z1 in wr.openings(doc, element, fr):
        kind = u"Door" if z0 < 1.0 else u"Window"
        row = {"x": int(round(x0 + fr.length / 2.0)), "y": int(round(z0)), "w": int(round(x1 - x0)),
               "h": int(round(z1 - z0)), "kind": kind}
        lp = hp.get((round(x0, 1), round(x1, 1), round(z0, 1), round(z1, 1)))
        if lp:
            row["poly"] = wr.simplify([(a + fr.length / 2.0, b) for a, b in lp])
        rows.append(row)
    try:
        poly = wr.outline(doc, element, fr)
    except Exception:
        poly = None
    shape = wr.simplify([(x + fr.length / 2.0, z) for x, z in poly]) if poly else None
    return rows, {"Lw": int(round(fr.length)), "Hw": int(round(fr.height)), "Tw": int(round(fr.thickness)),
                  "shape": shape}


def detect_openings(host, st):
    """Pick one wall (Wall, Block) or slab and read its cutouts from the
    model, doors and windows included, whatever shape the outline has. Returns
    (rows for the Openings table, size values for the Geometry section)."""
    doc = revit.doc
    els = [doc.GetElement(i) for i in TARGETS.get(host, [])]          # the element already picked: just re-read it
    els = [e for e in els if e is not None and e.IsValidObject]
    if not els:
        if host == u"Slab":
            els = _pick(u"Rebar, Slab: select the slab to read its cutouts from, then Finish. ESC goes back.", _FloorFilter())
        else:
            els = _pick(u"Rebar, Wall: select the wall to read its cutouts from, then Finish. ESC goes back.", _WallFilter())
        if not els:
            return None
        TARGETS[host] = [e.Id for e in els]                           # and remembered for the next Detect and for Apply
    return _geometry(host, els[0])


def apply_host(host, st):
    """Run the host's apply. Returns True when the window should close.
    Raises ValueError with a message the user can act on."""
    fn = APPLY.get(host)
    if fn is None:
        raise ValueError(u"Making {0} bars from this window is not wired yet..".format(host))
    del LAST[:]
    done = fn(st)
    if done and LAST and host in st:
        doc = revit.doc
        t = DB.Transaction(doc, u"Rebar settings")
        t.Start()
        try:
            import s43_key
            for el in LAST:
                stamp(el, host, st)
                s43_key.save_settings(el, st)
            t.Commit()
        except Exception:
            if t.HasStarted() and not t.HasEnded():
                t.RollBack()
    return done


PICK_FILTERS = {u"Pad": "_FootingFilter", u"Column": "_ColumnFilter", u"Beam": "_BeamFilter",
                u"Wall": "_WallFilter", u"Block": "_WallFilter", u"Nib": "_WallFilter", u"Slab": "_SlabFilter"}


def pick_targets(host, st):
    """Pick the elements for Apply (nothing is made). Returns (count, saved settings or None,
    (rows, size) read from the model when the element has no saved settings)."""
    flt = globals()[PICK_FILTERS[host]]()
    els = _pick(u"Rebar: pick the elements to work on, then Finish. ESC goes back.", flt)
    if not els:
        return None
    TARGETS[host] = [e.Id for e in els]
    saved = read_stamp(els[0])
    geo = None
    if host in (u"Wall", u"Block", u"Nib", u"Slab"):
        try:
            geo = _geometry(host, els[0])
        except Exception:
            geo = None
    return len(els), saved, geo
