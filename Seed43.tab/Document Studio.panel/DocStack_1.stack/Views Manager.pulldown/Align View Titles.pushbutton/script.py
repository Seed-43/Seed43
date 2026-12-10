# -*- coding: utf-8 -*-
# "Align View Titles"
# "Seed43"
# """
# Moves the view titles of the viewports you select so each sits against its
# view exactly where the master viewport's title sits against its view. Any
# view type works. Nothing else changes; one undo reverses it.
# """
import time

from pyrevit import revit, DB, forms
from Autodesk.Revit.UI.Selection import ObjectType, ISelectionFilter
from Autodesk.Revit.Exceptions import OperationCanceledException

doc = revit.doc
uidoc = revit.uidoc

# ── CONSTANTS ───────────────────────────────────────────────────────────────

TITLE = u"Align View Titles"
TOL = 1e-6
POPUP_DELAY = 1  # seconds before a pop-up that follows an earlier choice
HOW_PICK = u"Pick on this sheet"
HOW_LIST = u"Choose from a list (any sheet)"

# ── HELPERS (private to this file) ──────────────────────────────────────────

_state = {"asked": False}  # True once the master was chosen from a pop-up or pick


class _ViewportFilter(ISelectionFilter):
    """Only viewports can be picked."""

    def AllowElement(self, element):
        return isinstance(element, DB.Viewport)

    def AllowReference(self, reference, position):
        return False


def _label(vp):
    """'sheet / view name (view type)' for lists and the preview."""
    view = doc.GetElement(vp.ViewId)
    sheet = doc.GetElement(vp.SheetId)
    return u"{0} / {1}  ({2})".format(
        sheet.SheetNumber if sheet else u"?", view.Name if view else u"?",
        view.ViewType.ToString() if view else u"")


def title_rel(vp):
    """Where the title sits against the viewport box: (dx, dy) of the title's
    lower-left corner from the box's lower-left corner, in feet on the sheet."""
    box, lab = vp.GetBoxOutline(), vp.GetLabelOutline()
    return (lab.MinimumPoint.X - box.MinimumPoint.X,
            lab.MinimumPoint.Y - box.MinimumPoint.Y)


def _selected_viewports():
    out = []
    for eid in uidoc.Selection.GetElementIds():
        e = doc.GetElement(eid)
        if isinstance(e, DB.Viewport):
            out.append(e)
    return out


def _list_viewports(exclude, multiselect, title, button):
    """Choose viewports from a list of every viewport on every sheet."""
    every = [vp for vp in DB.FilteredElementCollector(doc).OfClass(DB.Viewport)
             if exclude is None or vp.Id != exclude.Id]
    names = dict((_label(vp), vp) for vp in every)
    picked = forms.SelectFromList.show(
        sorted(names), multiselect=multiselect, title=title, button_name=button)
    if not picked:
        return []
    return [names[n] for n in (picked if multiselect else [picked])]


def _pick_master():
    """The viewport whose title position is right: the one selected, one
    picked on the open sheet, or one chosen from the list (any sheet)."""
    chosen = _selected_viewports()
    if len(chosen) == 1:
        return chosen[0]
    _state["asked"] = True
    if isinstance(uidoc.ActiveView, DB.ViewSheet):
        how = forms.CommandSwitchWindow.show(
            [HOW_PICK, HOW_LIST], message=u"Master viewport (title in the right place)")
        if how is None:
            return None
        if how == HOW_PICK:
            with forms.WarningBar(title=u"Pick the viewport whose title is in the right place"):
                ref = uidoc.Selection.PickObject(ObjectType.Element, _ViewportFilter(),
                                                 u"Pick the master viewport")
            return doc.GetElement(ref.ElementId)
    found = _list_viewports(None, False, u"Master viewport (title in the right place)", u"Use")
    return found[0] if found else None


def _pick_targets(master):
    """The viewports to line up: picked on the open sheet and/or chosen from
    a list of every viewport (so views on other sheets can be included)."""
    found = []
    if isinstance(uidoc.ActiveView, DB.ViewSheet):
        if _state["asked"]:
            time.sleep(POPUP_DELAY)  # so the click that chose the master cannot hit this pop-up
        how = forms.CommandSwitchWindow.show(
            [HOW_PICK, HOW_LIST], message=u"Viewports to line up")
        if how is None:
            return []
        if how == HOW_PICK:
            with forms.WarningBar(title=u"Select the viewports to line up, then Finish"):
                refs = uidoc.Selection.PickObjects(ObjectType.Element, _ViewportFilter(),
                                                   u"Select the viewports to line up")
            found = [doc.GetElement(r.ElementId) for r in refs]
    if not found:
        found = _list_viewports(master, True, u"Views to line up (any sheet)", u"Line up")
    return [vp for vp in found if vp.Id != master.Id]

# ── ENTRY POINT ─────────────────────────────────────────────────────────────


def _main():
    master = _pick_master()
    if master is None:
        return
    try:
        want = title_rel(master)
    except Exception:
        forms.alert(u"The master viewport shows no view title.", title=TITLE)
        return
    targets = _pick_targets(master)
    if not targets:
        return

    plan = []
    for vp in targets:
        try:
            have = title_rel(vp)
        except Exception:
            continue  # no view title shown
        plan.append((vp, want[0] - have[0], want[1] - have[1]))
    todo = [p for p in plan if abs(p[1]) > TOL or abs(p[2]) > TOL]

    if not todo:
        return
    with revit.Transaction(TITLE):
        for vp, dx, dy in todo:
            vp.LabelOffset = vp.LabelOffset + DB.XYZ(dx, dy, 0)
        doc.Regenerate()


try:
    _main()
except OperationCanceledException:
    pass
