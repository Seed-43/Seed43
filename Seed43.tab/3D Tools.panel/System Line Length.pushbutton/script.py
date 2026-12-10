# -*- coding: utf-8 -*-
"""Members to system line length (with reverse).

EXTEND: DisallowJoinAtEnd both ends + join cutbacks and extensions = 0
        (member runs full system-line length, no join trimming).
JOIN, KEEP LENGTHS: members are joined, then each end gets a join
        cutback (or, where Revit ignores that, an end extension) that gives
        back what the join trimmed off or added, so the member looks
        exactly as it did unjoined.
REVERT: AllowJoinAtEnd both ends + join cutbacks and extensions = 0.
Scope: pre-selected Structural Framing, else all Structural Framing.
"""
import clr
clr.AddReference('RevitAPI')
clr.AddReference('RevitAPIUI')
from Autodesk.Revit.DB import (
    BuiltInCategory, BuiltInParameter, ElementId, FailureProcessingResult,
    FailureSeverity, FilteredElementCollector, GeometryInstance,
    IFailuresPreprocessor, Line, LocationCurve, Options, Solid, Transaction,
    TransactionGroup,
    ViewDetailLevel, XYZ,
)
from Autodesk.Revit.DB.Structure import StructuralFramingUtils
from Autodesk.Revit.UI import (
    TaskDialog, TaskDialogResult, TaskDialogCommandLinkId, TaskDialogCommonButtons,
)
from pyrevit import script

uidoc = __revit__.ActiveUIDocument
doc = uidoc.Document
FRAMING = ElementId(BuiltInCategory.OST_StructuralFraming)
MM = 304.8
CUTBACKS = (BuiltInParameter.START_JOIN_CUTBACK, BuiltInParameter.END_JOIN_CUTBACK)
EXTENSIONS = (BuiltInParameter.START_EXTENSION, BuiltInParameter.END_EXTENSION)

# --- Scope ---
elems = []
for eid in uidoc.Selection.GetElementIds():
    e = doc.GetElement(eid)
    if e is not None and e.Category is not None and e.Category.Id == FRAMING:
        elems.append(e)
scope_txt = "%d selected framing members" % len(elems)
if not elems:
    elems = list(FilteredElementCollector(doc)
                 .OfCategory(BuiltInCategory.OST_StructuralFraming)
                 .WhereElementIsNotElementType())
    scope_txt = "ALL %d framing members in the model" % len(elems)
if not elems:
    TaskDialog.Show("System Line Length", "No structural framing found.")
    script.exit()

# --- Mode dialog ---
td = TaskDialog("System Line Length")
td.MainInstruction = "Scope: " + scope_txt
td.AddCommandLink(TaskDialogCommandLinkId.CommandLink1,
                  "Extend to system line",
                  "DISALLOW join at both ends, join cutbacks and extensions = 0")
td.AddCommandLink(TaskDialogCommandLinkId.CommandLink2,
                  "Join, keep unjoined lengths",
                  "Members are joined but still run to the end of their system "
                  "line, as if unjoined (join cutbacks or end extensions)")
td.AddCommandLink(TaskDialogCommandLinkId.CommandLink3,
                  "Reverse",
                  "ALLOW join at both ends, join cutbacks and extensions = 0")
td.CommonButtons = TaskDialogCommonButtons.Cancel
td.DefaultButton = TaskDialogResult.Cancel
res = td.Show()
if res == TaskDialogResult.CommandLink1:
    mode = "extend"
elif res == TaskDialogResult.CommandLink2:
    mode = "join keep"
elif res == TaskDialogResult.CommandLink3:
    mode = "reverse"
else:
    script.exit()


# --- Helpers for "join, keep lengths" ---
class QuietFailures(IFailuresPreprocessor):
    """Drop warnings and take Revit's default fix for errors such as
    "Can't keep elements joined", so one bad join doesn't undo the run."""
    def PreprocessFailures(self, fa):
        resolved = False
        for f in fa.GetFailureMessages():
            if f.GetSeverity() == FailureSeverity.Warning:
                fa.DeleteWarning(f)
            elif f.HasResolutions():
                # e.g. two members end to end in line: "Unjoin Elements"
                fa.ResolveFailure(f)
                resolved = True
        if resolved:
            return FailureProcessingResult.ProceedWithCommit
        return FailureProcessingResult.Continue


_opt = Options()
_opt.DetailLevel = ViewDetailLevel.Fine


def _points(geo, acc):
    for g in geo:
        if isinstance(g, Solid) and g.Volume > 0:
            for edge in g.Edges:
                acc.extend(edge.Tessellate())
        elif isinstance(g, GeometryInstance):
            _points(g.GetInstanceGeometry(), acc)
    return acc


def span(e):
    """Where the member's solid starts and ends along its location line, in
    feet from the start point. None for curved or geometry-less members."""
    loc = e.Location
    if not isinstance(loc, LocationCurve) or not isinstance(loc.Curve, Line):
        return None
    o = loc.Curve.GetEndPoint(0)
    d = loc.Curve.Direction
    ts = [(p - o).DotProduct(d) for p in _points(e.get_Geometry(_opt), [])]
    return (min(ts), max(ts)) if ts else None


def set_cutbacks(e, value):
    """Join cutbacks and end extensions, both ends."""
    for bp in CUTBACKS + EXTENSIONS:
        p = e.get_Parameter(bp)
        if p is not None and not p.IsReadOnly:
            p.Set(value)


def _run(name, action, quiet=False):
    t = Transaction(doc, name)
    t.Start()
    if quiet:
        fho = t.GetFailureHandlingOptions()
        fho.SetFailuresPreprocessor(QuietFailures())
        t.SetFailureHandlingOptions(fho)
    out = action()
    t.Commit()
    return out


def join_keep_lengths(members):
    """Three steps, each committed so Revit settles the joins (and unjoins
    any it can't keep, such as members end to end in line) before the next
    step measures them. Returns the members left more than 1 mm off."""
    def unjoined():
        for e in members:
            for end in (0, 1):
                StructuralFramingUtils.DisallowJoinAtEnd(e, end)
            set_cutbacks(e, 0.0)
    _run("Unjoin", unjoined)
    free = dict((e.Id, span(e)) for e in members)

    def join():
        # Allowing alone doesn't join; a move there and back does.
        for e in members:
            for end in (0, 1):
                StructuralFramingUtils.AllowJoinAtEnd(e, end)
        nudge = XYZ(0, 0, 0.01)
        for e in members:
            e.Location.Move(nudge)
            e.Location.Move(nudge.Negate())
    _run("Join", join, quiet=True)

    def end_errors(e):
        """How much each end is short (+) or long (-) of its free length."""
        u, j = free.get(e.Id), span(e)
        if u is None or j is None:
            return None
        return (j[0] - u[0], u[1] - j[1])

    def give_back():
        # Every end stays joined. One end at a time, give back what the
        # join trimmed off (or added): first as a join cutback, and where
        # Revit ignores that (the member cut against the other at an apex,
        # for example) as an end extension. Regenerate and check after each
        # try, put back anything that doesn't help, and go round again
        # until nothing changes, as ends affect each other.
        tol = 0.5 / MM
        for _ in range(4):
            changed = False
            for e in members:
                for end in (0, 1):
                    for bp, sign in ((CUTBACKS[end], -1), (EXTENSIONS[end], 1)):
                        errs = end_errors(e)
                        if errs is None or abs(errs[end]) <= tol:
                            break
                        p = e.get_Parameter(bp)
                        if p is None or p.IsReadOnly:
                            continue
                        old, err = p.AsDouble(), errs[end]
                        try:
                            p.Set(old + sign * err)
                            doc.Regenerate()
                            better = abs(end_errors(e)[end]) < abs(err) - tol
                        except Exception:
                            better = False
                        if better:
                            changed = True
                        else:
                            p.Set(old)
                            doc.Regenerate()
            if not changed:
                break
    _run("Keep lengths", give_back, quiet=True)

    off = []
    for e in members:
        errs = end_errors(e)
        if errs and max(abs(x) for x in errs) > 1.0 / MM:
            off.append((e, max(abs(x) for x in errs) * MM))
    return off


# --- Apply ---
count = 0
off = []
try:
    if mode == "join keep":
        tg = TransactionGroup(doc, "System Line Length - join, keep lengths")
        tg.Start()
        try:
            off = join_keep_lengths(elems)
            tg.Assimilate()
        except Exception:
            tg.RollBack()
            raise
        count = len(elems)
    else:
        def plain():
            for e in elems:
                for end in (0, 1):
                    if mode == "reverse":
                        StructuralFramingUtils.AllowJoinAtEnd(e, end)
                    else:
                        StructuralFramingUtils.DisallowJoinAtEnd(e, end)
                set_cutbacks(e, 0.0)
            return len(elems)
        count = _run("System Line Length - " + mode, plain)
except Exception as ex:
    TaskDialog.Show("System Line Length - Error", str(ex))
    script.exit()

msg = {"extend": "Extended to system line",
       "join keep": "Joined, unjoined lengths kept",
       "reverse": "Joins allowed, cutbacks reset"}[mode]
text = "%s on %d members." % (msg, count)
if off:
    text += ("\n\n%d member(s) are joined but can't match their unjoined "
             "length, because Revit ignores both the cutback and the "
             "extension at that end:\n%s" % (len(off), "\n".join(
                 "%s  %s: %.0f mm" % (e.Id, e.Name, mm) for e, mm in off[:20])))
TaskDialog.Show("System Line Length", text)
