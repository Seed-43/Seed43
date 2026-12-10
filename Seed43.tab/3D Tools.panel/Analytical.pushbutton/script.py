# -*- coding: utf-8 -*-
# "Analytical"
# "Seed43"
# """
# Analytical model tools in one button, chosen from a switch window:
# Sync puts analytical lines back on their beams and columns (and makes any
# that are missing), Connect extends or trims member ends until they meet a
# member of the same material, Nodes On / Nodes Off show or hide the
# analytical nodes and system lines in the active view. Since Revit 2023
# the analytical model is separate and does not follow the physical steel.
# """

# ── IMPORTS ────────────────────────────────────────────────────────────────

from pyrevit import revit, DB, forms
from Autodesk.Revit.DB.Structure import (AnalyticalMember,
                                         AnalyticalStructuralRole,
                                         AnalyticalToPhysicalAssociationManager)
from Autodesk.Revit.UI import TaskDialog

doc = revit.doc
uidoc = revit.uidoc

# ── CONSTANTS ──────────────────────────────────────────────────────────────

BIC = DB.BuiltInCategory
BIP = DB.BuiltInParameter
MM = 1.0 / 304.8

FRAMING_CAT = DB.ElementId(BIC.OST_StructuralFraming)
COLUMN_CAT = DB.ElementId(BIC.OST_StructuralColumns)

MIN_LENGTH = 10 * MM    # shorter lines cannot be analytical

# --- Connect tolerances ---
REACH = 600 * MM        # furthest an end is extended or trimmed along its axis
OFFSET = 450 * MM       # furthest the end may shift sideways onto the target
                        # (purlins sit about half a rafter + half a purlin up)
END_SNAP = 50 * MM      # landing this close to the target's end uses that end
MERGE = 50 * MM         # loose ends this close together become one node
CONNECTED = 3 * MM      # an end already this close to another member is done
PARALLEL = 1e-6         # cross-product tolerance for parallel lines

# --- View display ---
# Nodes and the members' system lines between them.
NODE_CATS = (BIC.OST_AnalyticalNodes, BIC.OST_AnalyticalMember)
# Analytical Members subcategories kept hidden so only nodes and system lines
# show: Local Coordinate System (the RGB axes) and Cross Section. Built-in
# subcategory ids are fixed; names change with the Revit language.
HIDE_SUBCAT_IDS = (-2009666, -2001075)

TITLE = u"Analytical"

OPT_SYNC = u"Sync"
OPT_CONNECT = u"Connect"
OPT_STEEL = u"Connect Steel"
OPT_ON = u"Nodes On"
OPT_OFF = u"Nodes Off"

# ── HELPERS ────────────────────────────────────────────────────────────────


def _id_int(element_id):
    """Integer value of an ElementId (Value from 2024, IntegerValue before)."""
    return getattr(element_id, "Value", None) or element_id.IntegerValue


def _cat_id(element):
    """Category id of an element, or None."""
    cat = element.Category
    return cat.Id if cat else None


def _is_physical(element):
    """True for a structural framing or column instance."""
    return (isinstance(element, DB.FamilyInstance)
            and _cat_id(element) in (FRAMING_CAT, COLUMN_CAT))


def _manager():
    return AnalyticalToPhysicalAssociationManager \
        .GetAnalyticalToPhysicalAssociationManager(doc)


def _all_members():
    return list(DB.FilteredElementCollector(doc).OfClass(AnalyticalMember))


def _show(lines):
    TaskDialog.Show(TITLE, u"\n".join(lines))

# ── SYNC ───────────────────────────────────────────────────────────────────


def _level_z(element, level_param, offset_param):
    """Elevation of a column end from its level and offset parameters."""
    level = doc.GetElement(element.get_Parameter(level_param).AsElementId())
    if level is None:
        return None
    return level.Elevation + element.get_Parameter(offset_param).AsDouble()


def physical_curve(element):
    """Return the analytical line for a beam or column, or None.

    Beams and slanted columns use their location curve. A vertical column
    only has a location point, so its line runs up the centre from base
    level + offset to top level + offset.
    """
    loc = element.Location
    if isinstance(loc, DB.LocationCurve):
        return loc.Curve
    if not isinstance(loc, DB.LocationPoint):
        return None
    z0 = _level_z(element, BIP.FAMILY_BASE_LEVEL_PARAM,
                  BIP.FAMILY_BASE_LEVEL_OFFSET_PARAM)
    z1 = _level_z(element, BIP.FAMILY_TOP_LEVEL_PARAM,
                  BIP.FAMILY_TOP_LEVEL_OFFSET_PARAM)
    if z0 is None or z1 is None or abs(z1 - z0) < MIN_LENGTH:
        return None
    p = loc.Point
    return DB.Line.CreateBound(DB.XYZ(p.X, p.Y, z0), DB.XYZ(p.X, p.Y, z1))


def _same_curve(a, b):
    """True when two curves share both end points."""
    return (a.GetEndPoint(0).IsAlmostEqualTo(b.GetEndPoint(0))
            and a.GetEndPoint(1).IsAlmostEqualTo(b.GetEndPoint(1)))


def _all_physical():
    """Every structural framing and column instance in the model."""
    found = []
    for bic in (BIC.OST_StructuralFraming, BIC.OST_StructuralColumns):
        found.extend(DB.FilteredElementCollector(doc).OfCategory(bic)
                     .WhereElementIsNotElementType().ToElements())
    return found


def _sync_targets(mgr):
    """Physical elements to sync: the selection if it holds any, else all.

    A selected analytical member counts as its physical element, so either
    half of a pair can be picked.
    """
    picked = {}
    for eid in uidoc.Selection.GetElementIds():
        el = doc.GetElement(eid)
        if isinstance(el, AnalyticalMember):
            el = doc.GetElement(mgr.GetAssociatedElementId(eid))
        if el is not None and _is_physical(el):
            picked[_id_int(el.Id)] = el
    if picked:
        return list(picked.values()), True
    return _all_physical(), False


def sync(elements, mgr):
    """Move or create analytical members for the given physical elements.

    Returns:
        dict of counts: moved, created, unchanged, skipped (list of ids).
    """
    counts = {"moved": 0, "created": 0, "unchanged": 0, "skipped": []}
    for el in elements:
        curve = physical_curve(el)
        if curve is None:
            counts["skipped"].append(_id_int(el.Id))
            continue
        am_ids = list(mgr.GetAssociatedElementIds(el.Id))
        member = doc.GetElement(am_ids[0]) if am_ids else None
        try:
            # pieces left by an earlier Connect split are joined back into
            # one; Connect splits again where needed
            if len(am_ids) > 1:
                for extra in am_ids[1:]:
                    doc.Delete(extra)
                member.SetCurve(curve)
                counts["moved"] += 1
                continue
            if isinstance(member, AnalyticalMember):
                if _same_curve(member.GetCurve(), curve):
                    counts["unchanged"] += 1
                else:
                    member.SetCurve(curve)
                    counts["moved"] += 1
            else:
                member = AnalyticalMember.Create(doc, curve)
                if _cat_id(el) == COLUMN_CAT:
                    member.StructuralRole = \
                        AnalyticalStructuralRole.StructuralRoleColumn
                else:
                    member.StructuralRole = \
                        AnalyticalStructuralRole.StructuralRoleBeam
                mgr.AddAssociation(member.Id, el.Id)
                counts["created"] += 1
        except Exception:
            counts["skipped"].append(_id_int(el.Id))
    return counts

# ── CONNECT ────────────────────────────────────────────────────────────────

# --- Geometry ---


def _closest_params(p, d, q, e):
    """Parameters t, s of the closest points on lines p+t*d and q+s*e.

    Returns None for parallel lines.
    """
    a = d.DotProduct(d)
    b = d.DotProduct(e)
    c = e.DotProduct(e)
    w = p - q
    dw = d.DotProduct(w)
    ew = e.DotProduct(w)
    den = a * c - b * b
    if den < PARALLEL * a * c:
        return None
    return (b * ew - c * dw) / den, (a * ew - b * dw) / den


def _dist_to_segment(pt, a, b):
    """Shortest distance from a point to segment a-b."""
    ab = b - a
    t = max(0.0, min(1.0, (pt - a).DotProduct(ab) / ab.DotProduct(ab)))
    return pt.DistanceTo(a + ab.Multiply(t))

# --- Material groups ---


def material_groups(members, mgr):
    """Map member id -> material group, from its physical element.

    Steel only connects to steel, timber to timber and so on. A member with
    no physical element, or one Revit gives no material, is 'Unknown' and
    only connects to other unknowns.
    """
    groups = {}
    for m in members:
        group = u"Unknown"
        pid = mgr.GetAssociatedElementId(m.Id)
        el = doc.GetElement(pid) if pid else None
        if isinstance(el, DB.FamilyInstance):
            try:
                group = u"{}".format(el.StructuralMaterialType)
            except Exception:
                pass
        groups[_id_int(m.Id)] = group
    return groups

# --- Solver ---


class Connector(object):
    """Works out new member end points so like members meet."""

    # --- construction ---
    def __init__(self, members, groups, ends=None, columns=None,
                 along_axis=False):
        """Build from analytical members, or from ready-made ends.

        Args:
            members (list of AnalyticalMember): read when ends is None.
            groups (dict): id -> material group.
            ends (dict): id -> [start XYZ, end XYZ], used instead of members.
            columns (set of int): ids that are columns, with ends.
            along_axis (bool): True for physical steel, where an end may only
                extend or trim along its own line, never shift sideways
                (a purlin must stay on top of the rafter, not drop into it).
        """
        self.groups = groups
        self.along_axis = along_axis
        self.ends = ends if ends is not None else {}
        self.columns = columns if columns is not None else set()
        for m in (members if ends is None else []):
            c = m.GetCurve()
            if isinstance(c, DB.Line):
                key = _id_int(m.Id)
                self.ends[key] = [c.GetEndPoint(0), c.GetEndPoint(1)]
                if m.StructuralRole == \
                        AnalyticalStructuralRole.StructuralRoleColumn:
                    self.columns.add(key)
        self.original = dict((k, list(v)) for k, v in self.ends.items())

    # --- public methods ---
    def run(self, movable):
        """Move the ends of the movable members; return ends moved."""
        moved = 0
        # columns first, so beams then land on the column's final line
        order = [k for k in self.ends if k in self.columns and k in movable] + \
                [k for k in self.ends if k not in self.columns and k in movable]
        for key in order:
            for i in (0, 1):
                if self.is_connected(key, i):
                    continue
                landing = self._best_landing(key, i)
                if landing is not None:
                    self.ends[key][i] = landing
                    moved += 1
        self._merge(movable)
        return moved

    def changed(self):
        """id -> [start, end] for members whose line moved."""
        out = {}
        for k, (a, b) in self.ends.items():
            o0, o1 = self.original[k]
            if not (a.IsAlmostEqualTo(o0) and b.IsAlmostEqualTo(o1)):
                out[k] = [a, b]
        return out

    def is_connected(self, key, i):
        """True when end i of member key touches a like member."""
        pt = self.ends[key][i]
        for k2, (q0, q1) in self._like(key):
            if _dist_to_segment(pt, q0, q1) < CONNECTED:
                return True
        return False

    def loose(self, keys):
        """Split unconnected ends of the members in keys.

        Returns:
            (int, list of int): ends resting on a member of another material
            (a steel column on a concrete beam, read as a support), and ids
            of members with an end that touches nothing at all.
        """
        on_other = 0
        loose = set()
        for k in keys:
            if k not in self.ends:
                continue
            for i in (0, 1):
                if self.is_connected(k, i):
                    continue
                pt = self.ends[k][i]
                if any(_dist_to_segment(pt, q0, q1) < CONNECTED
                       for k2, (q0, q1) in self.ends.items() if k2 != k):
                    on_other += 1
                else:
                    loose.add(k)
        return on_other, sorted(loose)

    # --- private helpers ---
    def _like(self, key):
        """Other members of the same material group."""
        group = self.groups.get(key)
        return [(k, v) for k, v in self.ends.items()
                if k != key and self.groups.get(k) == group]

    def _best_landing(self, key, i):
        """Where end i should go to meet a like member, or None.

        The end moves along its own axis (extend or trim) to the point
        nearest the target's line, then across onto that line.
        """
        p0, p1 = self.ends[key]
        d = p1 - p0
        length = d.GetLength()
        best = None
        for k2, (q0, q1) in self._like(key):
            e = q1 - q0
            params = _closest_params(p0, d, q0, e)
            if params is None:
                continue
            t, s = params
            reach = abs(t - i) * length
            if reach > REACH:
                continue
            # keep at least half the member, so an end never flips past the middle
            if (i == 1 and t < 0.5) or (i == 0 and t > 0.5):
                continue
            slack = END_SNAP / e.GetLength()
            if s < -slack or s > 1 + slack:
                continue
            on_target = q0 + e.Multiply(max(0.0, min(1.0, s)))
            if on_target.DistanceTo(q0) < END_SNAP:
                on_target = q0
            elif on_target.DistanceTo(q1) < END_SNAP:
                on_target = q1
            on_axis = p0 + d.Multiply(t)
            offset = on_axis.DistanceTo(on_target)
            if offset > OFFSET:
                continue
            score = reach + offset
            if best is None or score < best[0]:
                best = (score, on_axis if self.along_axis else on_target)
        return best[1] if best else None

    def _merge(self, movable):
        """Pull like ends that sit close together onto one point."""
        flat = [(k, i) for k in self.ends for i in (0, 1)]
        for a in flat:
            for b in flat:
                if a == b or b[0] not in movable \
                        or self.groups.get(a[0]) != self.groups.get(b[0]):
                    continue
                gap = self.ends[a[0]][a[1]].DistanceTo(self.ends[b[0]][b[1]])
                if CONNECTED / 10 < gap < MERGE:
                    self.ends[b[0]][b[1]] = self.ends[a[0]][a[1]]


def _connect_targets(members, mgr):
    """Ids of members whose ends may move: the selection, or all."""
    wanted = set()
    for eid in uidoc.Selection.GetElementIds():
        el = doc.GetElement(eid)
        if isinstance(el, AnalyticalMember):
            wanted.add(_id_int(eid))
        elif el is not None and mgr.HasAssociation(eid):
            wanted.add(_id_int(mgr.GetAssociatedElementId(eid)))
    wanted &= set(_id_int(m.Id) for m in members)
    if wanted:
        return wanted, True
    return set(_id_int(m.Id) for m in members), False


def connect(members, movable, mgr):
    """Extend or trim member ends so like members meet.

    Returns:
        (Connector, int ends moved, list of failed ids). Call inside an open
        transaction.
    """
    solver = Connector(members, material_groups(members, mgr))
    moved = solver.run(movable)
    by_id = dict((_id_int(m.Id), m) for m in members)
    failed = []
    for key, (a, b) in solver.changed().items():
        if a.DistanceTo(b) < MIN_LENGTH:
            failed.append(key)
            continue
        try:
            by_id[key].SetCurve(DB.Line.CreateBound(a, b))
        except Exception:
            failed.append(key)
    solver.splits = split_at_landings(mgr, movable, solver.groups)
    return solver, moved, failed

# --- Splitting ---
# NOTE: Revit only joins analytical members that share an END node. A beam
# end landing part way along a column or rafter shows a red node, so the
# member it lands on is split there and both pieces share the node.


def _associate_piece(mgr, piece_id, source_id):
    """Link a new piece to the same physical element as its source."""
    if mgr.HasAssociation(piece_id):
        return
    from System.Collections.Generic import HashSet
    for phys_id in list(mgr.GetAssociatedElementIds(source_id)):
        try:
            analytical = HashSet[DB.ElementId]()
            for aid in mgr.GetAssociatedElementIds(phys_id):
                analytical.Add(aid)
            analytical.Add(piece_id)
            physical = HashSet[DB.ElementId]()
            physical.Add(phys_id)
            mgr.RemoveAssociation(phys_id)
            mgr.AddAssociation(analytical, physical)
        except Exception:
            pass


def _split_member(mgr, member, point):
    """Split a member at a point on it; return the new piece's id."""
    curve = member.GetCurve()
    a, b = curve.GetEndPoint(0), curve.GetEndPoint(1)
    ab = b - a
    param = (point - a).DotProduct(ab) / ab.DotProduct(ab)
    if hasattr(member, "Split") and member.CanSplit(param):   # Revit 2025+
        new_id = member.Split(param)
    else:
        member.SetCurve(DB.Line.CreateBound(a, point))
        piece = AnalyticalMember.Create(doc, DB.Line.CreateBound(point, b))
        piece.StructuralRole = member.StructuralRole
        try:
            piece.SectionTypeId = member.SectionTypeId
        except Exception:
            pass
        new_id = piece.Id
    _associate_piece(mgr, new_id, member.Id)
    return new_id


def split_at_landings(mgr, movable, groups):
    """Split like members where a movable member's end lands part way along.

    Returns:
        int: number of splits made.
    """
    pieces = {}
    for m in _all_members():
        c = m.GetCurve()
        if isinstance(c, DB.Line):
            pieces[_id_int(m.Id)] = m
    points = []
    for key in movable:
        if key in pieces:
            c = pieces[key].GetCurve()
            points += [(key, c.GetEndPoint(0)), (key, c.GetEndPoint(1))]
    splits = 0
    for key, pt in points:
        group = groups.get(key)
        for k2, other in list(pieces.items()):
            if k2 == key or groups.get(k2) != group:
                continue
            c = other.GetCurve()
            q0, q1 = c.GetEndPoint(0), c.GetEndPoint(1)
            if pt.DistanceTo(q0) < END_SNAP or pt.DistanceTo(q1) < END_SNAP:
                continue
            if _dist_to_segment(pt, q0, q1) >= CONNECTED:
                continue
            try:
                new_id = _split_member(mgr, other, pt)
            except Exception:
                continue
            new_key = _id_int(new_id)
            pieces[new_key] = doc.GetElement(new_id)
            groups[new_key] = groups.get(k2)
            splits += 1
            break
    return splits


def connect_steel(elements):
    """Extend or trim physical beam ends along their own line to meet steel.

    Beams, rafters and purlins move; columns are targets only, so a column
    keeps its base and top and the beam runs to its centreline (Revit cuts
    the beam back to the column face). Same material only. Call inside an
    open transaction.

    Args:
        elements (list of FamilyInstance): every beam and column, as targets.

    Returns:
        (Connector, int ends moved, list of failed ids, set of movable ids).
    """
    ends, groups, columns = {}, {}, set()
    by_id = {}
    for el in elements:
        curve = physical_curve(el)
        if not isinstance(curve, DB.Line):
            continue
        key = _id_int(el.Id)
        ends[key] = [curve.GetEndPoint(0), curve.GetEndPoint(1)]
        try:
            groups[key] = u"{}".format(el.StructuralMaterialType)
        except Exception:
            groups[key] = u"Unknown"
        if _cat_id(el) == COLUMN_CAT:
            columns.add(key)
        by_id[key] = el
    movable = set(k for k in ends if k not in columns
                  and isinstance(by_id[k].Location, DB.LocationCurve))
    solver = Connector(None, groups, ends=ends, columns=columns,
                       along_axis=True)
    moved = solver.run(movable)
    failed = []
    for key, (a, b) in solver.changed().items():
        if key not in movable or a.DistanceTo(b) < MIN_LENGTH:
            continue
        try:
            by_id[key].Location.Curve = DB.Line.CreateBound(a, b)
        except Exception:
            failed.append(key)
    return solver, moved, failed, movable

# ── VIEW DISPLAY ───────────────────────────────────────────────────────────


def _template_reason(view):
    """Why a view's categories cannot be changed, or None."""
    if view.ViewTemplateId != DB.ElementId.InvalidElementId:
        template = doc.GetElement(view.ViewTemplateId)
        name = template.Name if template else u"a view template"
        return u"controlled by view template '{}'".format(name)
    return None


def set_nodes_visible(view, visible):
    """Show or hide analytical nodes and system lines in a view.

    Showing also hides the members' Local Coordinate System and Cross
    Section subcategories, so only nodes and system lines appear.

    Returns:
        (list of str, str or None): what was changed, and a reason when the
        view would not allow it (template, sheet, schedule).
    """
    reason = _template_reason(view)
    if reason:
        return [], reason
    changed = []
    try:
        for bic in NODE_CATS:
            cat_id = DB.ElementId(bic)
            if view.CanCategoryBeHidden(cat_id) \
                    and view.GetCategoryHidden(cat_id) == visible:
                view.SetCategoryHidden(cat_id, not visible)
                changed.append(u"{} {}".format(
                    DB.Category.GetCategory(doc, bic).Name,
                    u"on" if visible else u"off"))
        if visible:
            members = DB.Category.GetCategory(doc, BIC.OST_AnalyticalMember)
            for sub in members.SubCategories:
                if _id_int(sub.Id) in HIDE_SUBCAT_IDS \
                        and view.CanCategoryBeHidden(sub.Id) \
                        and not view.GetCategoryHidden(sub.Id):
                    view.SetCategoryHidden(sub.Id, True)
                    changed.append(u"{} off".format(sub.Name))
    except Exception as err:
        return changed, u"{}".format(err)
    return changed, None


def _view_lines(changed, blocked):
    lines = []
    if changed:
        lines += [u"", u"This view: {}".format(u", ".join(changed))]
    if blocked:
        lines += [u"", u"View display not changed: {}".format(blocked)]
    return lines

# ── UI / ENTRY POINT ───────────────────────────────────────────────────────


def run_in_transaction(name, work):
    """Run work() in one transaction; return its result or None on error."""
    t = DB.Transaction(doc, u"{}: {}".format(TITLE, name))
    t.Start()
    try:
        result = work()
        t.Commit()
        return result
    except Exception as err:
        t.RollBack()
        _show([u"Nothing changed.", u"", u"{}".format(err)])
        return None


def do_sync():
    mgr = _manager()
    elements, from_selection = _sync_targets(mgr)
    if not elements:
        _show([u"No structural framing or columns found."])
        return

    # NOTE: putting lines back on the steel undoes any Connect, wherever the
    # steel itself stops short, so Sync always connects again afterwards.
    group = DB.TransactionGroup(doc, u"{}: {}".format(TITLE, OPT_SYNC))
    group.Start()
    counts = run_in_transaction(OPT_SYNC, lambda: sync(elements, mgr))
    if counts is None:
        group.RollBack()
        return
    members = _all_members()
    synced_ids = set(_id_int(mgr.GetAssociatedElementId(el.Id))
                     for el in elements if mgr.HasAssociation(el.Id))
    movable = synced_ids & set(_id_int(m.Id) for m in members)
    joined = run_in_transaction(
        OPT_CONNECT, lambda: (connect(members, movable, mgr),
                              set_nodes_visible(doc.ActiveView, True)))
    if joined is None:
        group.RollBack()
        return
    group.Assimilate()
    (solver, moved, failed), (changed, blocked) = joined
    on_other, loose = solver.loose(movable)
    lines = [
        u"Sync: checked {} {} beams and columns.".format(
            len(elements), u"selected" if from_selection else u"all"),
        u"",
        u"Moved back onto the steel:  {}".format(counts["moved"]),
        u"New analytical members:     {}".format(counts["created"]),
        u"Already in place:           {}".format(counts["unchanged"]),
        u"Ends then connected:        {}".format(moved),
        u"Split where a member lands: {}".format(solver.splits),
    ]
    if on_other:
        lines.append(u"Resting on another material: {} (supports)".format(
            on_other))
    if loose:
        lines.append(u"Still loose:                {}".format(len(loose)))
    lines += _view_lines(changed, blocked)
    if counts["skipped"]:
        more = u" ..." if len(counts["skipped"]) > 15 else u""
        lines += [u"", u"Skipped {}: {}{}".format(
            len(counts["skipped"]),
            u", ".join(str(i) for i in counts["skipped"][:15]), more)]
    _show(lines)


def do_connect():
    mgr = _manager()
    members = _all_members()
    if not members:
        _show([u"No analytical members in this model. Run Sync first."])
        return
    movable, from_selection = _connect_targets(members, mgr)

    def work():
        return connect(members, movable, mgr), \
            set_nodes_visible(doc.ActiveView, True)

    result = run_in_transaction(OPT_CONNECT, work)
    if result is None:
        return
    (solver, moved, failed), (changed, blocked) = result
    on_other, loose = solver.loose(movable)
    lines = [
        u"Connect: checked {} {} analytical members.".format(
            len(movable), u"selected" if from_selection else u"all"),
        u"Only like members join: steel to steel, timber to timber.",
        u"",
        u"Ends extended or trimmed:  {}".format(moved),
        u"Members changed:           {}".format(
            len(solver.changed()) - len(failed)),
        u"Split where a member lands: {}".format(solver.splits),
    ]
    if failed:
        lines.append(u"Could not change:          {}".format(
            u", ".join(str(i) for i in failed[:10])))
    if on_other:
        lines.append(u"Resting on another material: {} (supports)".format(
            on_other))
    if loose:
        more = u" ..." if len(loose) > 15 else u""
        lines += [u"", u"Still loose ({}): {}{}".format(
            len(loose), u", ".join(str(i) for i in loose[:15]), more),
            u"Nothing like them within {} mm (supports, cantilevers)."
            .format(int(REACH / MM))]
    _show(lines + _view_lines(changed, blocked))


def do_connect_steel():
    """Connect the physical beams, then Sync and Connect, as one undo."""
    elements = _all_physical()
    if not elements:
        _show([u"No structural framing or columns found."])
        return
    mgr = _manager()
    group = DB.TransactionGroup(doc, u"{}: {}".format(TITLE, OPT_STEEL))
    group.Start()
    steel = run_in_transaction(u"Steel", lambda: connect_steel(elements))
    if steel is None:
        group.RollBack()
        return
    synced = run_in_transaction(
        OPT_SYNC, lambda: sync(_all_physical(), mgr))
    members = _all_members()
    ids = set(_id_int(m.Id) for m in members)
    analytical = run_in_transaction(
        OPT_CONNECT, lambda: (connect(members, ids, mgr),
                              set_nodes_visible(doc.ActiveView, True)))
    if synced is None or analytical is None:
        group.RollBack()
        return
    group.Assimilate()

    solver, moved, failed, movable = steel
    (a_solver, a_moved, a_failed), (changed, blocked) = analytical
    on_other, loose = a_solver.loose(ids)
    lines = [
        u"Connect Steel",
        u"Only like members join: steel to steel, timber to timber.",
        u"",
        u"Beam ends extended or trimmed:  {}".format(moved),
        u"Beams changed:                  {}".format(
            len([k for k in solver.changed() if k in movable]) - len(failed)),
        u"Analytical lines re-synced:     {}".format(synced["moved"]),
        u"Analytical ends then connected: {}".format(a_moved),
        u"Split where a member lands:     {}".format(a_solver.splits),
    ]
    if failed:
        lines.append(u"Beams Revit would not move:     {}".format(
            u", ".join(str(i) for i in failed[:10])))
    if on_other:
        lines.append(u"Resting on another material:    {} (supports)"
                     .format(on_other))
    if loose:
        more = u" ..." if len(loose) > 15 else u""
        lines += [u"", u"Analytical still loose ({}): {}{}".format(
            len(loose), u", ".join(str(i) for i in loose[:15]), more)]
    _show(lines + _view_lines(changed, blocked))


def do_nodes(visible):
    name = OPT_ON if visible else OPT_OFF
    result = run_in_transaction(
        name, lambda: set_nodes_visible(doc.ActiveView, visible))
    if result is None:
        return
    changed, blocked = result
    if not changed and not blocked:
        _show([u"Analytical nodes are already {} in this view.".format(
            u"on" if visible else u"off")])
        return
    _show([name] + _view_lines(changed, blocked))


def choose_option():
    """Pick an option, or None if the switch window is closed.

    CommandSwitchWindow filters as you type: S, C, then Nodes On / Off.
    """
    return forms.CommandSwitchWindow.show(
        [OPT_SYNC, OPT_CONNECT, OPT_STEEL, OPT_ON, OPT_OFF],
        message=u"Analytical: type an option, then Enter")


def main():
    option = choose_option()
    if option == OPT_SYNC:
        do_sync()
    elif option == OPT_CONNECT:
        do_connect()
    elif option == OPT_STEEL:
        do_connect_steel()
    elif option == OPT_ON:
        do_nodes(True)
    elif option == OPT_OFF:
        do_nodes(False)


if __name__ == "__main__":
    main()
