# -*- coding: utf-8 -*-
"""Update Rebar: rebuild walls from the settings their last Apply saved on them (S43 Rebar Settings)."""
import os.path as op
import sys

from pyrevit import revit, DB, forms

__title__ = "Update\nRebar"

HERE = op.dirname(op.abspath(__file__))
BUTTON = op.join(op.dirname(HERE), u"..", u"Rebar.pushbutton")
BUTTON = op.normpath(BUTTON)
if BUTTON not in sys.path:
    sys.path.insert(0, BUTTON)

import revit_apply
import s43_key


def _walls(doc, uidoc):
    """The selected walls; with none selected, ask the user to pick them (never the whole model)."""
    els = [doc.GetElement(i) for i in uidoc.Selection.GetElementIds()]
    walls = [e for e in els if isinstance(e, DB.Wall)]
    if walls:
        return walls
    try:
        return revit_apply._pick(u"Update Rebar: pick the walls to update, then Finish. ESC cancels.",
                                 revit_apply._WallFilter()) or []
    except Exception:                                  # ESC
        return []


def main():
    doc, uidoc = revit.doc, revit.uidoc
    walls = _walls(doc, uidoc)
    if not walls:
        return
    try:
        done, missing = revit_apply.update_walls(doc, walls)
    except Exception as e:
        forms.alert(u"Could not update: {0}".format(e), title=u"Update Rebar")
        return
    msg = u"Updated {0} wall{1}.".format(done, u"" if done == 1 else u"s")
    if missing:
        msg += u"\n{0} selected wall{1} have no saved settings: apply the Rebar tool to them once.".format(
            len(missing), u"" if len(missing) == 1 else u"s")
    for note in revit_apply.LAST_NOTES:
        msg += u"\n" + note
    forms.alert(msg, title=u"Update Rebar")


main()
