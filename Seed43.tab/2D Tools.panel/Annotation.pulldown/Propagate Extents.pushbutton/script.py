# -*- coding: utf-8 -*-
# "Propagate Extents"
# "Seed43"
# """
# Copy how grids and levels look in one view to other views: which bubbles
# show, 2D or 3D ends, the 2D end positions and bubble elbows. Works between
# views on different levels and in cropped or scope-boxed views, where
# Revit's own Propagate Extents refuses.
# """
#
# Target: Revit 2022-2026, IronPython 2.

# ── IMPORTS ────────────────────────────────────────────────────────────────
from Autodesk.Revit.DB import (DatumEnds, DatumExtentType, FilteredElementCollector,
                               Grid, Level, SubTransaction, Transaction,
                               TransactionGroup, Transform, View, ViewSheet,
                               ViewType, Viewport, BuiltInParameter)
from Autodesk.Revit.Exceptions import OperationCanceledException
from Autodesk.Revit.UI.Selection import ISelectionFilter, ObjectType
import clr
clr.AddReference("PresentationCore")
clr.AddReference("PresentationFramework")
from System.Windows import Thickness
from System.Windows.Controls import CheckBox
from pyrevit import revit, forms
import os.path as op

doc = revit.doc
uidoc = revit.uidoc

# ── CONSTANTS ──────────────────────────────────────────────────────────────
TITLE = "Propagate Extents"
ENDS = (DatumEnds.End0, DatumEnds.End1)
TOL = 1.0 / 304.8                       # 1 mm, in feet
SKIP_TYPES = tuple(getattr(ViewType, n) for n in (
    "ThreeD", "DrawingSheet", "Schedule", "Legend", "DraftingView",
    "Rendering", "Walkthrough", "Report", "ProjectBrowser", "SystemBrowser",
    "Internal", "Undefined", "ColumnSchedule", "PanelSchedule", "CostReport",
    "LoadsReport", "PresureLossReport") if hasattr(ViewType, n))


# ── HELPERS (private to this file) ─────────────────────────────────────────
def safe(v):
    """Unicode-safe conversion. Revit strings can carry non-ASCII."""
    try:
        return unicode(v)
    except Exception:
        return str(v)


def same_pt(a, b):
    return a.DistanceTo(b) < TOL


def same_curve(a, b):
    return (same_pt(a.GetEndPoint(0), b.GetEndPoint(0)) and
            same_pt(a.GetEndPoint(1), b.GetEndPoint(1)))


def curve_in(datum, view):
    """The datum's 2D curve in the view, or None if it can't show there."""
    try:
        curves = datum.GetCurvesInView(DatumExtentType.ViewSpecific, view)
        return curves[0] if curves and curves.Count == 1 else None
    except Exception:
        return None


def parallel(a, b):
    return abs(abs(a.ViewDirection.DotProduct(b.ViewDirection)) - 1.0) < 1e-6


# ── CORE LOGIC ─────────────────────────────────────────────────────────────
# --- Source view and datums ---
def pick_source():
    """Active view, or the view in a viewport when a sheet is active."""
    view = doc.ActiveView
    if not isinstance(view, ViewSheet):
        return view
    sel = [doc.GetElement(i) for i in uidoc.Selection.GetElementIds()]
    vps = [e for e in sel if isinstance(e, Viewport)]
    if not vps:
        vps = [doc.GetElement(i) for i in view.GetAllViewports()]
    views = [doc.GetElement(vp.ViewId) for vp in vps]
    views = [v for v in views if v.ViewType not in SKIP_TYPES]
    if len(views) == 1:
        return views[0]
    if not views:
        return None
    names = dict((safe(v.Name), v) for v in views)
    pick = forms.SelectFromList.show(sorted(names), title=TITLE,
                                     button_name="Use as source")
    return names.get(pick)


class DatumFilter(ISelectionFilter):
    """Only grids and levels can be picked."""
    def AllowElement(self, e):
        return isinstance(e, (Grid, Level))

    def AllowReference(self, ref, pt):
        return False


def shown_datums(src):
    found = []
    for cls in (Grid, Level):
        found.extend(FilteredElementCollector(doc, src.Id).OfClass(cls))
    return [d for d in found if curve_in(d, src) is not None]


def source_datums(src):
    """Selected grids and levels; otherwise ask the user to pick them, or to
    take every one in the view. None means cancelled."""
    sel = [doc.GetElement(i) for i in uidoc.Selection.GetElementIds()]
    picked = [e for e in sel if isinstance(e, (Grid, Level))]
    if picked and doc.ActiveView.Id == src.Id:
        return picked
    options = ["All grids and levels in the view"]
    if doc.ActiveView.Id == src.Id:     # can only pick in the view itself
        options.insert(0, "Pick grids and levels")
    choice = forms.CommandSwitchWindow.show(
        options, message=u"Which grids and levels in {} should be copied?"
        .format(safe(src.Name)))
    if not choice:
        return None
    if choice.startswith("All"):
        return shown_datums(src)
    try:
        with forms.WarningBar(title=u"{}: Pick the grids and levels to copy, "
                              u"then click Finish".format(TITLE)):
            refs = uidoc.Selection.PickObjects(ObjectType.Element, DatumFilter(),
                                               "Pick grids and levels")
    except OperationCanceledException:
        return None
    return [doc.GetElement(r) for r in refs]


# --- Target views ---
def view_label(view):
    """'Structural Plan: Level 1', as in Revit's own Propagate Extents."""
    vft = doc.GetElement(view.GetTypeId())
    kind = safe(vft.FamilyName) if vft is not None else safe(view.ViewType)
    return u"{}: {}".format(kind, safe(view.Name))


class PickViewsWindow(forms.WPFWindow):
    """Tick list of target views, laid out like Revit's Propagate Extents
    dialog, with the same-scale filter underneath."""

    def __init__(self, src, views):
        forms.WPFWindow.__init__(self, op.join(op.dirname(__file__),
                                               "PickViews.xaml"))
        self.src = src
        self.rows = sorted(((view_label(v), v) for v in views),
                           key=lambda r: r[0].lower())
        self.ticked = set()
        self.picked = []
        self.same_scale_cb.Checked += self.refresh
        self.same_scale_cb.Unchecked += self.refresh
        self.ok_btn.Click += self.on_ok
        self.refresh()

    def remember(self):
        for cb in self.views_lb.Items:
            if cb.IsChecked:
                self.ticked.add(cb.Tag.Id)
            else:
                self.ticked.discard(cb.Tag.Id)

    def refresh(self, *args):
        self.remember()
        self.views_lb.Items.Clear()
        only_same = bool(self.same_scale_cb.IsChecked)
        for label, v in self.rows:
            if only_same and v.Scale != self.src.Scale:
                continue
            cb = CheckBox()
            cb.Content = label
            cb.Tag = v
            cb.Margin = Thickness(2, 2, 0, 2)
            cb.IsChecked = v.Id in self.ticked
            self.views_lb.Items.Add(cb)

    def on_ok(self, sender, args):
        self.remember()
        self.picked = [v for _l, v in self.rows if v.Id in self.ticked]
        if bool(self.same_scale_cb.IsChecked):
            self.picked = [v for v in self.picked if v.Scale == self.src.Scale]
        self.Close()


def pick_targets(src):
    views = []
    for v in FilteredElementCollector(doc).OfClass(View):
        try:
            if (v.IsTemplate or v.Id == src.Id or v.ViewType in SKIP_TYPES
                    or not parallel(v, src)):
                continue
        except Exception:
            continue
        views.append(v)
    if not views:
        return []
    win = PickViewsWindow(src, views)
    win.ShowDialog()
    return win.picked


# --- Leaders (bubble elbows) ---
def leader_pts(datum, end, view):
    ld = datum.GetLeader(end, view)
    return (ld.Anchor, ld.Elbow, ld.End) if ld else None


def copy_leader(datum, end, src, dst, move):
    """Give the dst bubble the same elbow as src. Returns 'same', 'set',
    'cannot remove' or 'failed'.
    NOTE: SetLeader shifts the bubble sideways on every call unless the
    model is regenerated first, so regenerate before and after each one.
    Revit works out the anchor (bubble centre) itself, so only the elbow
    and the end point are set."""
    ls = leader_pts(datum, end, src)
    ld = leader_pts(datum, end, dst)
    if ls is None:
        return "same" if ld is None else "cannot remove"
    want = [move.OfPoint(p) for p in ls]
    if ld and all(same_pt(a, b) for a, b in zip(ld, want)):
        return "same"
    _anchor, elbow, tip = want
    for steps in ((("End", "Elbow"),), (("End",), ("Elbow",)),
                  (("Elbow",), ("End",))):
        st = SubTransaction(doc)
        st.Start()
        try:
            if datum.GetLeader(end, dst) is None:
                datum.AddLeader(end, dst)
            doc.Regenerate()
            for attrs in steps:
                lead = datum.GetLeader(end, dst)
                if "End" in attrs:
                    lead.End = tip
                if "Elbow" in attrs:
                    lead.Elbow = elbow
                datum.SetLeader(end, dst, lead)
                doc.Regenerate()
            got = leader_pts(datum, end, dst)
            if got and all(same_pt(a, b) for a, b in zip(got, want)):
                st.Commit()
                return "set"
        except Exception:
            pass
        st.RollBack()
    return "failed"


# --- One datum into one view ---
def propagate(datum, src, dst, stats):
    sc = curve_in(datum, src)
    dc = curve_in(datum, dst)
    if sc is None or dc is None:
        stats["hidden"] += 1
        return
    # Slide the source curve along the view direction onto the target's
    # plane: plans on other levels, sections at other depths.
    n = dst.ViewDirection
    gap = n.Multiply((dc.GetEndPoint(0) - sc.GetEndPoint(0)).DotProduct(n))
    move = Transform.CreateTranslation(gap)
    src_types = [datum.GetDatumExtentTypeInView(e, src) for e in ENDS]

    # 2D end positions
    if DatumExtentType.ViewSpecific in src_types:
        for e in ENDS:
            if datum.GetDatumExtentTypeInView(e, dst) != DatumExtentType.ViewSpecific:
                datum.SetDatumExtentType(e, dst, DatumExtentType.ViewSpecific)
        want = sc.CreateTransformed(move)
        if not same_curve(want, curve_in(datum, dst)):
            datum.SetCurveInView(DatumExtentType.ViewSpecific, dst, want)
            stats["moved"] += 1
        doc.Regenerate()
    # 2D or 3D per end, as in the source
    for e, t in zip(ENDS, src_types):
        if datum.GetDatumExtentTypeInView(e, dst) != t:
            datum.SetDatumExtentType(e, dst, t)
    # Bubbles and elbows
    for e in ENDS:
        on = datum.IsBubbleVisibleInView(e, src)
        if on != datum.IsBubbleVisibleInView(e, dst):
            if on:
                datum.ShowBubbleInView(e, dst)
            else:
                datum.HideBubbleInView(e, dst)
            stats["bubbles"] += 1
        res = copy_leader(datum, e, src, dst, move)
        if res == "set":
            stats["elbows"] += 1
        elif res != "same":
            stats["notes"].append(u"{} {}: elbow {}".format(
                safe(dst.Name), safe(datum.Name), res))


def main():
    src = pick_source()
    if src is None or src.ViewType in SKIP_TYPES:
        forms.alert("Open the view to copy from, or its sheet, and run this "
                    "again.", title=TITLE)
        return
    datums = source_datums(src)
    if datums is None:
        return
    if not datums:
        forms.alert(u"No grids or levels show in {}.".format(safe(src.Name)),
                    title=TITLE)
        return
    targets = pick_targets(src)
    if not targets:
        return

    stats = {"moved": 0, "bubbles": 0, "elbows": 0, "hidden": 0, "notes": []}
    tg = TransactionGroup(doc, TITLE)
    tg.Start()
    for dst in targets:
        t = Transaction(doc, u"{}: {}".format(TITLE, safe(dst.Name)))
        t.Start()
        for d in datums:
            try:
                propagate(d, src, dst, stats)
            except Exception as ex:
                stats["notes"].append(u"{} {}: {}".format(
                    safe(dst.Name), safe(d.Name), safe(ex).split("\n")[0]))
        t.Commit()
    tg.Assimilate()

    lines = [u"Copied {} grid(s)/level(s) from {} to {} view(s).".format(
                 len(datums), safe(src.Name), len(targets)),
             u"Ends moved: {}   Bubbles switched: {}   Elbows set: {}".format(
                 stats["moved"], stats["bubbles"], stats["elbows"])]
    if stats["hidden"]:
        lines.append(u"Not shown in a target view (skipped): {}".format(
            stats["hidden"]))
    if stats["notes"]:
        lines.append(u"")
        lines.extend(stats["notes"][:15])
    forms.alert(u"\n".join(lines), title=TITLE, warn_icon=bool(stats["notes"]))


if __name__ == "__main__":
    main()
