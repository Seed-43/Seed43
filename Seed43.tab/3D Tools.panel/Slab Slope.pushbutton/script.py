# -*- coding: utf-8 -*-
# "Slab Slope"
# "Seed43"
# """
# Apply a constant fall to a floor/slab through shape editing. You give the
# slope (1:100, 1%, 1 deg), pick the TOP edges (they stay at the current slab
# level, 0) and then the LOW edges. The slab falls from the top edges to the
# low line at that slope, whatever its outline; anything behind a top edge
# stays flat. Top and low picks can also be grids, reference planes, lines,
# edges of other elements or points, on or off the slab. When top edges sit on both sides of the low line (a valley),
# you choose to keep the slope on both sides (one side's top moves off 0) or
# keep both tops at 0 (the other side's slope changes to suit).
# """
import os
import re
import math
import time
import traceback

from System.Collections.Generic import List

from pyrevit import revit, DB, forms

from Snippets._ref_lines import read_ref_line
from Autodesk.Revit.UI.Selection import ObjectType, ISelectionFilter
from Autodesk.Revit.Exceptions import OperationCanceledException

doc = revit.doc
uidoc = revit.uidoc

# ── CONSTANTS ───────────────────────────────────────────────────────────────

TITLE = u"Slab Slope"
DEFAULT_SLOPE = u"1:100"
MATCH_WORDS = (u"match", u"m", u"elements", u"auto")
TOL = 0.005                    # ft (~1.5 mm): vertex "is on a line"
MAX_SLOPE = 1.0                # tan(45 deg); anything steeper is a typo
MM = 304.8

# Text for the orange bar (forms.WarningBar) shown across the top while picking.
BAR_SLAB = (u"Slab Slope: click the slab to slope. ESC cancels.")
BAR_TOP = (u"Slab Slope, step 1 of 2: click every TOP line (stays at the "
           u"current slab level): slab edges, grids, reference planes, lines, "
           u"edges of other elements (linked models too), or a point. TAB "
           u"cycles. Then Finish.")
BAR_LOW = (u"Slab Slope, step 2 of 2: click every LOW line (the bottom of "
           u"the fall): slab edges, grids, reference planes, lines, edges of "
           u"other elements (linked models too), or a point. TAB cycles. "
           u"Then Finish.")
BAR_MATCH = (u"Slab Slope, match: click every line the slab should meet "
             u"(slab edges, linked beams or walls, grids, lines). TAB cycles. "
             u"Then Finish.")
BAR_SIDE_SLOPE = (u"Slab Slope: click the top line that stays at slab level. "
                  u"Both sides fall at {0}; the other top will move up or "
                  u"down to suit. ESC cancels.")
BAR_SIDE_LEVEL = (u"Slab Slope: click a top line that stays at {0}. The other "
                  u"side's slope changes to meet slab level. ESC cancels.")
NUDGE = 2.0 / MM               # ft: a crease point that will not sit on the
                               # slab edge goes this far inside instead


# ── HELPERS (private to this file) ──────────────────────────────────────────

# --- Log ---
LOG_PATH = os.path.join(os.environ.get("APPDATA", ""), "Seed43", "logs",
                        "slab_slope.log")


def _log(message):
    """Append one line to the run log; never lets logging break the tool."""
    try:
        folder = os.path.dirname(LOG_PATH)
        if not os.path.isdir(folder):
            os.makedirs(folder)
        with open(LOG_PATH, "a") as handle:
            line = u"{0}  {1}\n".format(time.strftime("%H:%M:%S"), message)
            handle.write(line.encode("utf-8"))
    except Exception:
        pass


def _xyz(p):
    return u"({0:.3f}, {1:.3f}, {2:.3f})".format(p.X, p.Y, p.Z)


def _describe_ref(ref):
    """One line saying what a pick hit, for the log."""
    try:
        el = doc.GetElement(ref)
        text = u"element {0} {1}".format(
            el.Id.Value if hasattr(el.Id, "Value") else el.Id.IntegerValue,
            type(el).__name__)
        if ref.LinkedElementId != DB.ElementId.InvalidElementId:
            text += u" | linked element {0}".format(ref.LinkedElementId)
        text += u" | ref type {0}".format(ref.ElementReferenceType)
        if ref.GlobalPoint is not None:
            text += u" | hit {0}".format(_xyz(ref.GlobalPoint))
        return text
    except Exception as err:
        return u"unreadable reference ({0})".format(err)


# --- Slope input ---
def parse_slope(text):
    """Return a slope as rise over run (0.01 = 1:100) from free text.

    Accepts 1:100, 1/100, 1%, 1 deg / 1 degree / 1° and a bare number,
    which is read as a percentage.
    """
    t = (text or u"").strip().lower().replace(unichr(176), u"deg")
    t = t.replace(u" ", u"").replace(u",", u".")
    if not t:
        raise ValueError(u"No slope entered.")
    try:
        m = re.match(r"^([0-9.]+)(deg|degree|degrees)$", t)
        if m:
            value = math.tan(math.radians(float(m.group(1))))
        elif t.endswith(u"%"):
            value = float(t[:-1]) / 100.0
        elif u":" in t or u"/" in t:
            a, b = re.split(r"[:/]", t, 1)
            value = float(a) / float(b)
        else:
            value = float(t) / 100.0
    except (ValueError, ZeroDivisionError):
        raise ValueError(u"Could not read '{0}' as a slope. Try 1:100, 1%, "
                         u"or 1 deg.".format(text))
    if value <= 0 or value > MAX_SLOPE:
        raise ValueError(u"Slope must be above 0 and no steeper than 45 deg.")
    return value


def ratio(slope):
    """Slope as 1:N text."""
    n = 1.0 / slope
    return u"1:{0:.0f}".format(n) if n >= 10 else u"1:{0:.1f}".format(n)


# --- Picking ---
class _FloorFilter(ISelectionFilter):
    """Only floors/slabs can be picked."""

    def AllowElement(self, element):
        return isinstance(element, DB.Floor)

    def AllowReference(self, reference, position):
        return True


class _AnyFilter(ISelectionFilter):
    """Anything in the model can be picked as a reference."""

    def AllowElement(self, element):
        return True

    def AllowReference(self, reference, position):
        return True


def _ref_line(ref):
    """_ref_line_raw, plus a log line for what was picked and what it gave."""
    _log(u"pick: " + _describe_ref(ref))
    try:
        a, b, straight = _ref_line_raw(ref)
    except Exception as err:
        _log(u"  -> could not read: {0}".format(err))
        raise
    _log(u"  -> {0} {1} to {2}".format(
        u"line" if straight else u"point", _xyz(a), _xyz(b)))
    return a, b, straight


def _ref_line_raw(ref):
    """(start, end, straight) of a picked reference, in this or a linked
    model; see Snippets/_ref_lines.py."""
    return read_ref_line(doc, ref, TOL)


def pick_lines(prompt):
    """Pick several references. Returns [(a, b, straight)]."""
    refs = uidoc.Selection.PickObjects(ObjectType.PointOnElement,
                                       _AnyFilter(), prompt)
    lines = [_ref_line(r) for r in refs]
    if not lines:
        raise ValueError(u"Nothing picked.")
    return lines


def get_floor():
    """The one selected floor, or ask the user to click one."""
    sel = [doc.GetElement(i) for i in uidoc.Selection.GetElementIds()]
    floors = [e for e in sel if isinstance(e, DB.Floor)]
    if len(floors) == 1:
        floor = floors[0]
    else:
        with forms.WarningBar(title=BAR_SLAB):
            ref = uidoc.Selection.PickObject(
                ObjectType.Element, _FloorFilter(), u"Pick the slab")
        floor = doc.GetElement(ref)
    return floor


def _is_foundation_slab(floor):
    """True for a Structural Foundations slab.

    NOTE: Revit does not allow shape editing on those (SlabShapeEditor.Enable
    does nothing, which used to surface as "no shape-edit points"), so the
    tool offers to replace them with a normal Floor.
    """
    cat = floor.Category
    return cat is not None and cat.Id.Equals(
        DB.ElementId(DB.BuiltInCategory.OST_StructuralFoundation))


# --- Converting a foundation slab to a floor ---
# Instance parameters copied across to the replacement floor.
_COPY_PARAMS = (
    DB.BuiltInParameter.FLOOR_HEIGHTABOVELEVEL_PARAM,
    DB.BuiltInParameter.FLOOR_PARAM_IS_STRUCTURAL,
    DB.BuiltInParameter.PHASE_CREATED,
    DB.BuiltInParameter.PHASE_DEMOLISHED,
    DB.BuiltInParameter.ALL_MODEL_MARK,
    DB.BuiltInParameter.ALL_MODEL_INSTANCE_COMMENTS,
)


def _type_thickness(floor_type):
    try:
        return floor_type.GetCompoundStructure().GetWidth()
    except Exception:
        return 0.0


def choose_floor_type(slab):
    """Ask whether to replace a foundation slab, and with which Floor type.

    Returns the chosen FloorType, or None to cancel.
    """
    if not forms.alert(
            u"This is a Foundation Slab and Revit cannot shape-edit those."
            u"\n\nThe tool can replace it with a normal Floor of the same "
            u"outline, level and offset. The old slab is deleted, so rebar "
            u"hosted on it, tags and schedule rows pointing at it are lost "
            u"(one undo brings it all back). Separate openings are not "
            u"copied."
            u"\n\nReplace it?",
            title=TITLE, yes=True, no=True):
        return None
    thickness = _type_thickness(doc.GetElement(slab.GetTypeId()))
    types = [t for t in DB.FilteredElementCollector(doc).OfClass(DB.FloorType)
             if t.Category is not None and t.Category.Id.Equals(
                 DB.ElementId(DB.BuiltInCategory.OST_Floors))]
    types.sort(key=lambda t: (abs(_type_thickness(t) - thickness),
                              DB.Element.Name.GetValue(t)))
    labels = {}
    for t in types:
        name = u"{0} ({1:.0f} mm)".format(DB.Element.Name.GetValue(t),
                                         _type_thickness(t) * MM)
        labels[name] = t
    if not labels:
        forms.alert(u"There is no Floor type in this project to replace it "
                    u"with.", title=TITLE)
        return None
    choice = forms.CommandSwitchWindow.show(
        sorted(labels.keys(), key=lambda n: types.index(labels[n])),
        message=u"Replace it with which Floor type? (closest thickness "
                u"first; the slab was {0:.0f} mm)".format(thickness * MM))
    return labels.get(choice)


def convert_to_floor(slab, floor_type):
    """Create a normal Floor with the slab's outline, level and settings,
    delete the slab and return the new floor. Needs an open transaction."""
    sketch = doc.GetElement(slab.SketchId)
    loops = List[DB.CurveLoop]()
    for arr in sketch.Profile:
        loop = DB.CurveLoop()
        for curve in arr:
            loop.Append(curve)
        loops.Add(loop)
    new = DB.Floor.Create(doc, loops, floor_type.Id, slab.LevelId)
    doc.Regenerate()
    for bip in _COPY_PARAMS:
        src, dst = slab.get_Parameter(bip), new.get_Parameter(bip)
        if src is None or dst is None or dst.IsReadOnly or not src.HasValue:
            continue
        try:
            if src.StorageType == DB.StorageType.Double:
                dst.Set(src.AsDouble())
            elif src.StorageType == DB.StorageType.Integer:
                dst.Set(src.AsInteger())
            elif src.StorageType == DB.StorageType.ElementId:
                dst.Set(src.AsElementId())
            elif src.StorageType == DB.StorageType.String:
                dst.Set(src.AsString())
        except Exception:
            pass                            # a value the new floor refuses
    doc.Delete(slab.Id)
    return new


def slab_top_z(floor):
    """Elevation of a flat slab's top: its level plus its height offset.

    NOTE: ProjectElevation, not Elevation. Picked points are in the model's
    internal coordinates, and Level.Elevation is measured from the project
    base point, which can be hundreds of metres away.
    """
    level = doc.GetElement(floor.LevelId)
    offset = floor.get_Parameter(DB.BuiltInParameter.FLOOR_HEIGHTABOVELEVEL_PARAM)
    return level.ProjectElevation + (offset.AsDouble() if offset is not None else 0.0)


def _length(e):
    return math.hypot(e[1].X - e[0].X, e[1].Y - e[0].Y)


# ── CORE LOGIC ──────────────────────────────────────────────────────────────

class Fall(object):
    """The geometry of the fall: the low line and the top edges either side.

    u(p) is a point's distance in plan from the low line, positive on one
    side and negative on the other. `sides` maps +1 / -1 to the distance from
    the low line to the nearest top edge on that side; a side with no top
    edges is missing from it.
    """

    # --- construction ---
    def __init__(self, top_edges, low_edges):
        self.top_edges = top_edges
        self.low_edges = low_edges
        # The low line's direction comes from a straight low edge; with only
        # curved low edges, from a straight top edge instead.
        straight = ([e for e in low_edges if e[2]] or
                    [e for e in top_edges if e[2]])
        if not straight:
            raise ValueError(u"Pick at least one straight edge or line, it "
                             u"sets the direction of the fall.")
        a, b, _ = max(straight, key=_length)
        length = _length((a, b))
        if length < TOL:
            raise ValueError(u"That edge is vertical in plan, pick another.")
        self.origin = a
        self.nx = -(b.Y - a.Y) / length
        self.ny = (b.X - a.X) / length

        lows = [self._t(p) for e in low_edges for p in (e[0], e[1])]
        if max(lows) - min(lows) > 0.05:          # ~15 mm
            raise ValueError(u"The low edges must lie on one straight line, "
                             u"parallel to the top edges.")
        self.t_low = sum(lows) / len(lows)

        self.sides = {}
        self.top_points = []
        for e in top_edges:
            us = [self.u(e[0]), self.u(e[1])]
            if min(us) < -TOL and max(us) > TOL:
                raise ValueError(u"A top edge crosses the low line.")
            side = 1 if sum(us) > 0 else -1
            near = min(abs(x) for x in us)
            if near < TOL:
                raise ValueError(u"A top edge touches the low line.")
            self.sides[side] = min(self.sides.get(side, near), near)
            self.top_points.extend([(e[0], side), (e[1], side)])

    # --- public methods ---
    def u(self, p):
        """Signed plan distance of p from the low line (ft)."""
        return self._t(p) - self.t_low

    def two_sided(self):
        """True when top edges sit both sides of the low line at different
        distances, so slope and levels cannot both be kept."""
        return (len(self.sides) == 2 and
                abs(self.sides[1] - self.sides[-1]) > TOL)

    def side_of(self, edge):
        """Which side of the low line a picked edge is on (+1 / -1)."""
        us = [self.u(edge[0]), self.u(edge[1])]
        side = 1 if sum(us) > 0 else -1
        if side not in self.sides:
            raise ValueError(u"That edge is not on a side with top edges.")
        return side

    def two_sided_levels(self, slope, keep_slope, side):
        """Low level and top levels for a valley.

        `side` sets the fall at `slope` and its top stays at 0. With
        keep_slope the other side also falls at `slope`, so its top ends
        above or below 0; otherwise the other top stays at 0 and its slope
        changes to suit.
        """
        other = -side
        low = -slope * self.sides[side]
        top_other = low + slope * self.sides[other] if keep_slope else 0.0
        return low, {side: 0.0, other: top_other}

    def single_levels(self, slope):
        """Low level and top levels when one fit serves: top edges on one
        side only, or both sides the same distance from the low line."""
        side = list(self.sides.keys())[0]
        return -slope * self.sides[side], dict((s, 0.0) for s in self.sides)

    def level_at(self, p, low, tops, slope):
        """Target offset (ft) for a vertex at p."""
        for q, side in self.top_points:
            if abs(q.X - p.X) < TOL and abs(q.Y - p.Y) < TOL:
                return tops[side]
        u = self.u(p)
        side = 1 if u > 0 else -1
        dist = abs(u)
        if side in self.sides:
            d = self.sides[side]
            if dist >= d:
                return tops[side]           # behind the top edge: flat
            return low + (tops[side] - low) * dist / d
        return low - slope * dist           # no top edge this side: keep falling

    def lines(self):
        """u values that need a crease: the low line and each top line."""
        return [0.0] + [d * s for s, d in self.sides.items()]

    # --- private helpers ---
    def _t(self, p):
        return (p.X - self.origin.X) * self.nx + (p.Y - self.origin.Y) * self.ny


class MatchFall(Fall):
    """A slab surface that meets several picked lines at their own heights.

    Used by `match`: every picked line (slab edges, linked beams, walls)
    is a control line with its own distance across the slab and its own
    height. Between two lines the slab falls in a straight line; outside the
    first and last it stays flat at that line's height. So lines at
    different heights give a different slope in each strip.
    """

    # --- construction ---
    def __init__(self, edges, slab_z):
        straight = [e for e in edges if e[2]]
        if not straight:
            raise ValueError(u"Pick at least one straight edge or line, it "
                             u"sets the direction of the fall.")
        a, b, _ = max(straight, key=_length)
        length = _length((a, b))
        if length < TOL:
            raise ValueError(u"That edge is vertical in plan, pick another.")
        self.origin = a
        self.nx = -(b.Y - a.Y) / length
        self.ny = (b.X - a.X) / length
        self.t_low = 0.0
        self.top_edges, self.low_edges = edges, []
        found = []
        for e in edges:
            us = [self.u(e[0]), self.u(e[1])]
            if max(us) - min(us) > 0.05:
                raise ValueError(u"All picked lines must run parallel to "
                                 u"each other.")
            if abs(e[0].Z - e[1].Z) > 0.05:
                raise ValueError(u"A picked line is itself sloped along its "
                                 u"length. Pick lines that are level.")
            found.append((sum(us) / 2.0, (e[0].Z + e[1].Z) / 2.0 - slab_z))
        found.sort()
        self.controls = []
        for u, z in found:
            if self.controls and abs(u - self.controls[-1][0]) < TOL:
                if abs(z - self.controls[-1][1]) > 0.01:
                    raise ValueError(u"Two picks sit at the same place but "
                                     u"at different heights.")
                continue
            self.controls.append((u, z))
        if len(self.controls) < 2:
            raise ValueError(u"Pick lines at two or more different places "
                             u"across the slab.")

    # --- public methods ---
    def lines(self):
        return [u for u, z in self.controls]

    def level_at(self, p, low, tops, slope):
        u = self.u(p)
        if u <= self.controls[0][0]:
            return self.controls[0][1]
        if u >= self.controls[-1][0]:
            return self.controls[-1][1]
        for (u0, z0), (u1, z1) in zip(self.controls[:-1], self.controls[1:]):
            if u0 <= u <= u1:
                return z0 + (z1 - z0) * (u - u0) / (u1 - u0)
        return self.controls[-1][1]


# --- Shape editing (Revit 2025 renamed DrawPoint / DrawSplitLine) ---
def _add_point(editor, p):
    fn = getattr(editor, "AddPoint", None) or getattr(editor, "DrawPoint")
    try:
        return fn(p)
    except Exception:
        return None


def _add_split(editor, a, b):
    fn = (getattr(editor, "AddSplitLine", None) or
          getattr(editor, "DrawSplitLine"))
    fn(a, b)


# --- Slab outline ---
def _slab_loops(floor):
    """The top face outline(s) as lists of points (arcs tessellated)."""
    loops = []
    for r in DB.HostObjectUtils.GetTopFaces(floor):
        face = floor.GetGeometryObjectFromReference(r)
        if face is None:
            continue
        for loop in face.GetEdgesAsCurveLoops():
            pts = []
            for c in loop:
                pts.extend(list(c.Tessellate())[:-1])
            if len(pts) >= 3:
                loops.append(pts)
    return loops


def _inside(p, loops):
    """Even-odd test in plan, so openings count as outside."""
    inside = False
    for pts in loops:
        n = len(pts)
        for i in range(n):
            a, b = pts[i], pts[(i + 1) % n]
            if (a.Y > p.Y) != (b.Y > p.Y):
                x = a.X + (p.Y - a.Y) * (b.X - a.X) / (b.Y - a.Y)
                if x > p.X:
                    inside = not inside
    return inside


def _crossings(loops, fall, target):
    """Points where the line u == target crosses the slab outline."""
    hits = []
    for pts in loops:
        n = len(pts)
        for i in range(n):
            p, q = pts[i], pts[(i + 1) % n]
            up, uq = fall.u(p) - target, fall.u(q) - target
            if abs(up) > TOL and abs(uq) > TOL and up * uq < 0:
                hits.append(p + (q - p) * (up / (up - uq)))
    return hits


def _add_line_points(editor, fall, loops, target):
    """Shape points where a reference line off the slab edges crosses the
    outline, so the line can be creased. Returns how many were added."""
    along = DB.XYZ(fall.ny, -fall.nx, 0)
    count = 0
    for h in _crossings(loops, fall, target):
        if _add_point(editor, h) is None:
            # NOTE: Revit may want the point inside the outline, not on it.
            for s in (1, -1):
                q = h + along * (s * NUDGE)
                if _inside(q, loops) and _add_point(editor, q) is not None:
                    break
            else:
                continue
        count += 1
    if count:
        doc.Regenerate()
    return count


def _add_creases(editor, fall, floor):
    """Split the slab along the low line and the top lines.

    Stops Revit triangulating across a change of slope. A line that crosses
    the slab (a grid, say) gets shape points where it meets the outline
    first. Skipped where the line is just one picked boundary edge, which is
    creased already.
    """
    def near(p, q):
        return abs(p.X - q.X) < TOL and abs(p.Y - q.Y) < TOL

    loops = _slab_loops(floor)
    picked = fall.top_edges + fall.low_edges
    count = 0
    for target in fall.lines():
        _add_line_points(editor, fall, loops, target)
        verts = [v for v in editor.SlabShapeVertices
                 if abs(fall.u(v.Position) - target) < TOL]
        if len(verts) < 2:
            continue
        verts.sort(key=lambda v: v.Position.X * fall.ny - v.Position.Y * fall.nx)
        if len(verts) == 2 and any(
                (near(verts[0].Position, e[0]) and near(verts[1].Position, e[1])) or
                (near(verts[0].Position, e[1]) and near(verts[1].Position, e[0]))
                for e in picked):
            continue
        # Split each stretch of the line that runs across the slab; a
        # stretch over a notch or opening is left alone.
        for a, b in zip(verts[:-1], verts[1:]):
            mid = (a.Position + b.Position) * 0.5
            if loops and not _inside(mid, loops):
                continue
            try:
                _add_split(editor, a, b)
                count += 1
            except Exception:
                pass                        # boundary already creased there
            doc.Regenerate()
    return count


def apply_slope(floor, fall, low, tops, slope):
    """Set every shape-edit vertex of `floor` to the fall.

    Must run in an open transaction. Returns a dict of what was done,
    including a read-back of the vertex heights from the model.
    """
    editor = floor.GetSlabShapeEditor()
    if editor.IsEnabled:
        editor.ResetSlabShape()
        doc.Regenerate()
    # NOTE: ResetSlabShape also switches shape editing off, leaving no
    # vertices, so Enable has to follow it too.
    if not editor.IsEnabled:
        editor.Enable()
    doc.Regenerate()
    creases = _add_creases(editor, fall, floor)

    verts = list(editor.SlabShapeVertices)
    if not editor.IsEnabled or not verts:
        raise ValueError(u"Revit would not turn on shape editing for this "
                         u"slab (it gave no shape-edit points). Slabs in a "
                         u"group, or of a foundation type, cannot be "
                         u"shape-edited.")
    before, wanted = {}, {}
    for v in verts:
        p = v.Position
        key = (round(p.X, 3), round(p.Y, 3))
        before[key] = p.Z
        wanted[key] = fall.level_at(p, low, tops, slope)
        editor.ModifySubElement(v, wanted[key])
    doc.Regenerate()

    # Read the model back: each vertex must now sit at its old z + offset.
    worst, checked = 0.0, 0
    for v in editor.SlabShapeVertices:
        key = (round(v.Position.X, 3), round(v.Position.Y, 3))
        if key in before:
            worst = max(worst, abs(v.Position.Z - (before[key] + wanted[key])))
            checked += 1
    return {"vertices": len(verts), "checked": checked, "creases": creases,
            "worst_mm": worst * MM,
            "low_mm": low * MM,
            "levels_mm": sorted(set(round(w * MM, 1) for w in wanted.values()))}


# ── UI / ENTRY POINT ────────────────────────────────────────────────────────

def main():
    _log(u"---- Slab Slope started (log: {0})".format(LOG_PATH))
    try:
        _main()
    except Exception:
        _log(u"CRASH:" + unichr(10) + traceback.format_exc())
        forms.alert(u"Slab Slope hit an unexpected error. Details are in "
                    + LOG_PATH, title=TITLE)
    _log(u"---- finished")


def _main():
    text = forms.ask_for_string(
        default=DEFAULT_SLOPE,
        prompt=u"Fall (examples: 1:100, 1%, 1 deg), or type match to take "
               u"the slope from the heights of the elements you pick:",
        title=TITLE)
    _log(u"input: {0!r}".format(text))
    if text is None:
        return
    try:
        match = text.strip().lower() in MATCH_WORDS
        slope = None if match else parse_slope(text)
        floor = get_floor()
        _log(u"slab {0} category {1} type {2}".format(
            floor.Id, floor.Category.Name if floor.Category else None,
            DB.Element.Name.GetValue(doc.GetElement(floor.GetTypeId()))))
        replace_with = None
        if _is_foundation_slab(floor):
            replace_with = choose_floor_type(floor)
            if replace_with is None:
                return
        if match:
            with forms.WarningBar(title=BAR_MATCH):
                edges = pick_lines(u"Pick every line the slab should meet, "
                                   u"then Finish")
            fall = MatchFall(edges, slab_top_z(floor))
            low, tops, slope = 0.0, {}, 0.0
            _log(u"match controls (u ft, offset ft): {0}".format(
                fall.controls))
            lines = [u"{0:.2f} m across: {1:+.0f} mm".format(u * MM / 1000.0,
                                                             z * MM)
                     for u, z in fall.controls]
            if not forms.alert(
                    u"The slab will meet these lines at these heights "
                    u"(from the current slab level):" + unichr(10) + unichr(10)
                    + unichr(10).join(lines) + unichr(10) + unichr(10)
                    + u"Between them it falls in a straight line. Apply?",
                    title=TITLE, yes=True, no=True):
                return
        else:
            # the orange bar at the top says what to do next
            with forms.WarningBar(title=BAR_TOP) as bar:
                top_edges = pick_lines(u"Pick the TOP lines, then Finish")
                bar.message_tb.Text = BAR_LOW
                low_edges = pick_lines(u"Pick the LOW lines, then Finish")
            _log(u"top picks: {0}, low picks: {1}".format(
                len(top_edges), len(low_edges)))
            fall = Fall(top_edges, low_edges)
            _log(u"fall: sides {0}, t_low {1:.3f}".format(
                dict((k, round(v, 3)) for k, v in fall.sides.items()),
                fall.t_low))
    except OperationCanceledException:
        _log(u"cancelled during picking")
        return
    except ValueError as err:
        _log(u"stopped: {0}".format(err))
        forms.alert(unicode(err), title=TITLE)
        return

    if match:
        pass                    # levels already read from the elements
    elif fall.two_sided():
        # The two sides are different lengths, so the slope and the top
        # levels cannot all be kept: ask which to keep, then which side.
        keep_slope_text = u"Keep slope {0}, adjust levels one side".format(
            ratio(slope))
        keep_level_text = u"Keep levels, adjust slope one side"
        choice = forms.CommandSwitchWindow.show(
            [keep_slope_text, keep_level_text],
            message=u"The two sides are different lengths. Keep the slope "
                    u"or keep the top edges level?")
        if not choice:
            return
        keep_slope = choice == keep_slope_text
        bar_text = (BAR_SIDE_SLOPE if keep_slope else BAR_SIDE_LEVEL).format(
            ratio(slope))
        try:
            with forms.WarningBar(title=bar_text):
                ref = uidoc.Selection.PickObject(
                    ObjectType.PointOnElement, _AnyFilter(),
                    u"Pick a TOP line on the side that sets the levels")
            side = fall.side_of(_ref_line(ref))
        except OperationCanceledException:
            return
        except ValueError as err:
            forms.alert(unicode(err), title=TITLE)
            return
        low, tops = fall.two_sided_levels(slope, keep_slope, side)
    else:
        low, tops = fall.single_levels(slope)

    if replace_with is None and floor.GetSlabShapeEditor().IsEnabled:
        if not forms.alert(
                u"This slab already has shape editing. It will be reset and "
                u"replaced with the new slope.",
                title=TITLE, yes=True, no=True):
            return

    _log(u"applying: low {0:.4f}, tops {1}, slope {2:.5f}".format(
        low, tops, slope))
    tx = DB.Transaction(doc, u"Slab Slope")
    tx.Start()
    try:
        if replace_with is not None:
            floor = convert_to_floor(floor, replace_with)
        info = apply_slope(floor, fall, low, tops, slope)
        tx.Commit()
        _log(u"done: {0}".format(info))
    except Exception as err:
        tx.RollBack()
        _log(u"FAILED, rolled back:" + unichr(10) + traceback.format_exc())
        forms.alert(u"Nothing changed. Revit said: {0}".format(err),
                    title=TITLE)
        return

    # Quiet on success; only speak up if the model does not match what was set.
    if info["worst_mm"] >= 0.5:
        forms.alert(
            u"The slope was applied but Revit's vertex heights differ from "
            u"what was set (worst error {0:.2f} mm over {1} vertices). Check "
            u"the slab.".format(info["worst_mm"], info["checked"]),
            title=TITLE)


if __name__ == "__main__":
    main()
