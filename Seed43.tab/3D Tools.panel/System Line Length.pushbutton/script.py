# -*- coding: utf-8 -*-
"""Members to system line length (with reverse).

EXTEND: DisallowJoinAtEnd both ends + Start/End Join Cutback = 0
        (member runs full system-line length, no join trimming).
REVERT: AllowJoinAtEnd both ends + Start/End Join Cutback = 0.
Scope: pre-selected Structural Framing, else all Structural Framing.
"""
import clr
clr.AddReference('RevitAPI')
clr.AddReference('RevitAPIUI')
from Autodesk.Revit.DB import (
    BuiltInCategory, BuiltInParameter, FilteredElementCollector, Transaction,
)
from Autodesk.Revit.DB.Structure import StructuralFramingUtils
from Autodesk.Revit.UI import (
    TaskDialog, TaskDialogResult, TaskDialogCommandLinkId, TaskDialogCommonButtons,
)
from pyrevit import script

uidoc = __revit__.ActiveUIDocument
doc = uidoc.Document
FRAMING = int(BuiltInCategory.OST_StructuralFraming)

# --- Scope ---
elems = []
for eid in uidoc.Selection.GetElementIds():
    e = doc.GetElement(eid)
    if e is not None and e.Category is not None and e.Category.Id.IntegerValue == FRAMING:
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
                  "DISALLOW join at both ends, join cutbacks = 0")
td.AddCommandLink(TaskDialogCommandLinkId.CommandLink2,
                  "Reverse",
                  "ALLOW join at both ends, join cutbacks = 0")
td.CommonButtons = TaskDialogCommonButtons.Cancel
td.DefaultButton = TaskDialogResult.Cancel
res = td.Show()
if res == TaskDialogResult.CommandLink1:
    allow = False
elif res == TaskDialogResult.CommandLink2:
    allow = True
else:
    script.exit()

# --- Apply ---
count = 0
t = Transaction(doc, "System Line Length - " + ("reverse" if allow else "extend"))
t.Start()
try:
    for e in elems:
        for end in (0, 1):
            if allow:
                StructuralFramingUtils.AllowJoinAtEnd(e, end)
            else:
                StructuralFramingUtils.DisallowJoinAtEnd(e, end)
        for bp in (BuiltInParameter.START_JOIN_CUTBACK, BuiltInParameter.END_JOIN_CUTBACK):
            p = e.get_Parameter(bp)
            if p is not None and not p.IsReadOnly:
                p.Set(0.0)
        count += 1
    t.Commit()
except Exception as ex:
    t.RollBack()
    TaskDialog.Show("System Line Length - Error", str(ex))
    script.exit()

TaskDialog.Show("System Line Length",
                "%s on %d members." % ("Joins allowed, cutbacks reset" if allow
                                       else "Extended to system line", count))
