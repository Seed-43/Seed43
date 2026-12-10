# -*- coding: utf-8 -*-
"""
Picking for the terrain tools (Terrain Shape, Terrain Fill, 3D Tools): the
terrain, lines, face points and a height, asked the same way in each tool.
The geometry is in _terrain.py.

Every function raises OperationCanceledException (ESC in a pick) or
Cancelled (Cancel in a dialog); catch CANCELLED to handle both in one try.
"""
from pyrevit import revit, DB, forms
from Autodesk.Revit.UI.Selection import ObjectType, ISelectionFilter
from Autodesk.Revit.Exceptions import OperationCanceledException

from Snippets import _terrain as core
from Snippets import _userdata

LOG_PATH = _userdata.user_path("Terrain", "terrain_log.txt")

class Cancelled(Exception):
    """The user pressed Cancel or ESC in one of these steps. Revit's own
    OperationCanceledException can't be created from Python (no public
    constructor), so tools catch this together with it."""


CANCELLED = (OperationCanceledException, Cancelled)

KEEP = u"Keep the line's own height"
SET_LEVEL = u"Set it to a level + offset"
PICK_OBJECT = u"Pick a face (e.g. top of a slab) + offset"


def start_log(tool):
    """A RunLog for one run, headed with the model and view it ran in."""
    log = core.RunLog(tool, LOG_PATH)
    try:
        doc = revit.doc
        log.line(u"Model: {0}".format(doc.Title))
        log.line(u"View: {0} ({1})".format(revit.active_view.Name,
                                            revit.active_view.ViewType))
        log.line(u"Revit {0}".format(doc.Application.VersionNumber))
    except Exception as ex:
        log.line(u"(could not read the model: {0})".format(ex))
    return log


class TopoFilter(ISelectionFilter):
    def AllowElement(self, element):
        return isinstance(element, DB.Toposolid)

    def AllowReference(self, reference, position):
        return True


class NotTerrainFilter(ISelectionFilter):
    """Anything but the terrain, so its faces can't be picked by mistake."""

    def AllowElement(self, element):
        return not isinstance(element, DB.Toposolid)

    def AllowReference(self, reference, position):
        return True


def get_toposolid(bar, log=core.NULL_LOG):
    """The one selected toposolid, or ask for a click on one."""
    doc, uidoc = revit.doc, revit.uidoc
    sel = [doc.GetElement(i) for i in uidoc.Selection.GetElementIds()]
    topos = [e for e in sel if isinstance(e, DB.Toposolid)]
    if len(topos) == 1:
        topo = topos[0]
    else:
        with forms.WarningBar(title=bar):
            ref = uidoc.Selection.PickObject(ObjectType.Element, TopoFilter(),
                                             u"Pick the terrain")
        topo = doc.GetElement(ref)
    log.line(u"Terrain: id {0}, {1}{2}".format(
        topo.Id.Value, DB.Element.Name.GetValue(topo),
        u" (was selected)" if len(topos) == 1 else u""))
    return topo


def pick_lines(bar, prompt, log=core.NULL_LOG, what=u"Lines"):
    """Several edges, grids, reference planes or lines (not the terrain)."""
    doc, uidoc = revit.doc, revit.uidoc
    with forms.WarningBar(title=bar):
        refs = uidoc.Selection.PickObjects(ObjectType.PointOnElement,
                                           NotTerrainFilter(), prompt)
    log.line(u"{0}: {1} picked".format(what, len(refs)))
    out = [core.ref_geometry(doc, r, log) for r in refs]
    return [g for g in out if g is not None]


def pick_face_points(bar, prompt, log=core.NULL_LOG, what=u"Face points"):
    """Points clicked on faces (not the terrain): each one's height is the
    face's height where it was clicked."""
    with forms.WarningBar(title=bar):
        refs = revit.uidoc.Selection.PickObjects(ObjectType.Face,
                                                 NotTerrainFilter(), prompt)
    log.line(u"{0}: {1} picked".format(what, len(refs)))
    for r in refs:
        log.line(u"  pick: {0}, point {1}".format(core.describe(revit.doc, r),
                                                  log.pt(r.GlobalPoint)))
    return [r.GlobalPoint for r in refs if r.GlobalPoint is not None]


def pick_terrain_point(bar, prompt, log=core.NULL_LOG):
    """One point clicked on the terrain itself (used to say which side)."""
    with forms.WarningBar(title=bar):
        ref = revit.uidoc.Selection.PickObject(ObjectType.PointOnElement,
                                               TopoFilter(), prompt)
    log.line(u"Side click: {0} on {1}".format(log.pt(ref.GlobalPoint),
                                             core.describe(revit.doc, ref)))
    return ref.GlobalPoint


class _LevelItem(forms.TemplateListItem):
    @property
    def name(self):
        return u"{0}   (RL {1:.3f})".format(self.item.Name,
                                            self.item.Elevation * 0.3048)


def ask_height(title, what, keep_label=KEEP, face_first=False, log=core.NULL_LOG):
    """None to keep the line's own height, otherwise a model Z: a level's
    ProjectElevation, or the height of a face picked on an object, plus an
    offset in mm. face_first lists the face pick first."""
    doc, uidoc = revit.doc, revit.uidoc
    options = ([PICK_OBJECT, SET_LEVEL, keep_label] if face_first
               else [keep_label, SET_LEVEL, PICK_OBJECT])
    choice = forms.CommandSwitchWindow.show(
        options, message=u"Height for {0}:".format(what))
    if not choice:
        raise Cancelled()
    log.line(u"Height choice for {0}: {1}".format(what, choice))
    if choice == keep_label:
        return None
    if choice == SET_LEVEL:
        levels = sorted(DB.FilteredElementCollector(doc).OfClass(DB.Level),
                        key=lambda l: l.ProjectElevation)
        level = forms.SelectFromList.show(
            [_LevelItem(l) for l in levels], title=u"Level for {0}".format(what),
            button_name=u"Use this level", multiselect=False)
        if not level:
            raise Cancelled()
        base, base_name = level.ProjectElevation, level.Name
        log.line(u"  level: {0}, model Z {1} mm".format(level.Name,
                                                       log.mm(level.ProjectElevation)))
    else:
        bar = u"{0}: click a face on the object whose height {1} should take. " \
              u"ESC cancels.".format(title, what)
        with forms.WarningBar(title=bar):
            ref = uidoc.Selection.PickObject(ObjectType.Face, NotTerrainFilter(),
                                             u"Pick a face for the height")
        base, base_name = ref.GlobalPoint.Z, u"the picked face"
        log.line(u"  face: {0}, point {1}".format(core.describe(doc, ref),
                                                 log.pt(ref.GlobalPoint)))
    text = forms.ask_for_string(default=u"0", prompt=u"Offset from {0} in mm "
                                u"(negative is below):".format(base_name),
                                title=title)
    if text is None:
        raise Cancelled()
    try:
        offset = float(text.strip() or 0) / core.MM
    except ValueError:
        forms.alert(u"'{0}' is not a number of mm.".format(text), title=title)
        raise Cancelled()
    log.line(u"  offset {0} mm, height {1} mm".format(text, log.mm(base + offset)))
    return base + offset
