# -*- coding: utf-8 -*-
"""
Terrain Shape - cut a Toposolid down to a line, at levels taken from
picked points, by shape editing.

Pick the terrain, then:
  1. HIGH lines (green): the terrain keeps the height it has now along
     these, or is set to a level, or to the height of a face picked on an
     object, plus an offset.
  2. LOW lines (red): the bottom of the cut runs along these.
  3. LEVEL points (red arrows): click a face on each pile where the ground
     should be; the face's height is used. The low line slopes between
     these levels.
The terrain itself can't be picked in any step. Geometry:
lib/Snippets/_terrain.py, picking: lib/Snippets/_terrain_pick.py.
"""
from pyrevit import revit, forms

from Snippets import _terrain as core
from Snippets import _terrain_pick as pick

TITLE = u"Terrain Shape"

BAR_TOPO = u"Terrain Shape: click the terrain (toposolid) to shape. ESC cancels."
BAR_HIGH = (u"Terrain Shape, step 1 of 3: click the HIGH line(s), the top of "
            u"the cut. You choose its height next. Then Finish.")
BAR_LOW = (u"Terrain Shape, step 2 of 3: click the LOW line(s), where the "
           u"bottom of the cut runs. Then Finish.")
BAR_LEVEL = (u"Terrain Shape, step 3 of 3: click a FACE on each pile where "
             u"the ground should be; that face's height is used. Then Finish.")


def main(log):
    try:
        topo = pick.get_toposolid(BAR_TOPO, log)
        high = pick.pick_lines(BAR_HIGH, u"Pick the HIGH lines, then Finish",
                               log, u"HIGH lines")
        high_z = pick.ask_height(TITLE, u"the HIGH line",
                                 keep_label=u"Keep the ground's current height",
                                 log=log)
        low = pick.pick_lines(BAR_LOW, u"Pick the LOW lines, then Finish",
                              log, u"LOW lines")
        levels = pick.pick_face_points(BAR_LEVEL,
                                       u"Pick a face on each pile, then Finish",
                                       log, u"LEVEL points")
    except pick.CANCELLED:
        log.line(u"Cancelled by the user.")
        return
    try:
        plan = core.Plan(topo, high, low, levels, high_z=high_z, log=log)
    except ValueError as ex:
        log.line(u"Stopped: {0}".format(ex))
        forms.alert(unicode(ex), title=TITLE)
        return

    with revit.Transaction(TITLE):
        report = core.apply_plan(topo, plan, log=log)

    msg = (u"Terrain shaped: {added} points added, {creases} crease lines, "
           u"{removed} old points removed inside the area.").format(**report)
    if plan.high_off:
        msg += u"\n\n{0} points of the high line were off the terrain.".format(
            plan.high_off)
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
