# -*- coding: utf-8 -*-
"""
Terrain Fill - fill a Toposolid flat, up to a line, on one side of it, by
shape editing.

Pick the terrain, then:
  1. LEVEL: pick a face (e.g. the top of the slab), set a level, or keep
     the edges' own heights, plus an offset.
  2. EDGES: the edges the fill stops at, e.g. the slab edge and the top
     edges of the walls. The fill can't cross them.
  3. SIDE: click the terrain where you want the fill.
The fill is flat at that level and spreads out from the click until it
reaches the edges or ground that is already higher (at most 10 m from the
edges). Geometry:
lib/Snippets/_terrain.py, picking: lib/Snippets/_terrain_pick.py.
"""
from pyrevit import revit, forms

from Snippets import _terrain as core
from Snippets import _terrain_pick as pick

TITLE = u"Terrain Fill"

BAR_TOPO = u"Terrain Fill: click the terrain (toposolid) to fill. ESC cancels."
BAR_LINE = (u"Terrain Fill, step 2 of 3: click the EDGES the fill stops at, e.g. "
            u"the slab edge and the wall tops. Then Finish.")
BAR_SIDE = (u"Terrain Fill, step 3 of 3: click the TERRAIN where you want the "
            u"fill. ESC cancels.")


def main(log):
    try:
        topo = pick.get_toposolid(BAR_TOPO, log)
        level_z = pick.ask_height(TITLE, u"the fill (step 1 of 3)",
                                  keep_label=u"Keep the edges' own heights",
                                  face_first=True, log=log)
        edges = pick.pick_lines(BAR_LINE, u"Pick the edges, then Finish",
                                log, u"Edges")
        side = pick.pick_terrain_point(BAR_SIDE, u"Click the side to fill", log)
    except pick.CANCELLED:
        log.line(u"Cancelled by the user.")
        return
    try:
        fill = core.Fill(topo, edges, side, level_z=level_z, log=log)
    except ValueError as ex:
        log.line(u"Stopped: {0}".format(ex))
        forms.alert(unicode(ex), title=TITLE)
        return
    if not fill.points:
        log.line(u"Stopped: nothing to fill.")
        forms.alert(u"Nothing to fill: the ground where you clicked is already "
                    u"at or above the fill level, or the click is on the wrong "
                    u"side of an edge.\n\nLog: {0}".format(pick.LOG_PATH),
                    title=TITLE)
        return

    with revit.Transaction(TITLE):
        report = core.apply_fill(topo, fill, log=log)

    msg = (u"Terrain filled: {raised} old points raised, {added} points added, "
           u"{creases} crease lines along the edges.").format(**report)
    if report['outside']:
        msg += u"\n\n{0} points fell outside the terrain and were skipped.".format(
            report['outside'])
    msg += u"\n\nLog: {0}".format(pick.LOG_PATH)
    forms.alert(msg, title=TITLE, warn_icon=False)


def run():
    """main() with the run log: always saved, and any error is written to
    it with its traceback, then shown with where the log is."""
    log = pick.start_log(TITLE)
    try:
        main(log)
    except Exception as ex:
        import traceback
        log.line(u"ERROR: {0}".format(ex))
        log.line(traceback.format_exc())
        forms.alert(u"{0} failed: {1}\n\nDetails are in the log:\n{2}".format(
            TITLE, ex, pick.LOG_PATH), title=TITLE)
    finally:
        log.save()


run()
