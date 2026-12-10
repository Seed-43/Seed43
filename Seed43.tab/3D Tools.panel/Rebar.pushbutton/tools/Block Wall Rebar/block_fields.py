# -*- coding: utf-8 -*-
"""The left panel of Block Wall Rebar: what is asked, in order. Used by the
window to fill and read the form, and by the script that writes the XAML."""

FREE = [(u"free", u"Free end"), (u"corner", u"Corner"), (u"tee", u"T-junction")]
COUNT = [(u"1", u"1 bar"), (u"2", u"2 bars")]

FIELDS = [
    (u"section", u"Wall (for the drawings)"),
    (u"text", u"wall_l", u"Length", u"Wall length. The drawings use this; Apply sets each picked wall out from its own size.", u"mm"),
    (u"text", u"wall_h", u"Height", u"Wall height", u"mm"),
    (u"text", u"wall_t", u"Thickness", u"Wall thickness", u"mm"),
    (u"choice", u"join_l", u"Left end", u"What the left end meets, for the corner bars in the drawing", FREE),
    (u"choice", u"join_r", u"Right end", u"What the right end meets, for the corner bars in the drawing", FREE),
    (u"group", u"op_on", u"Opening in the drawing", u"Show a window or door opening in the drawings", [
        (u"text", u"op_x", u"From the left end", u"Distance from the left end to the opening's left edge", u"mm"),
        (u"text", u"op_w", u"Width", u"Opening width", u"mm"),
        (u"text", u"op_sill", u"Sill height", u"Height of the opening's bottom edge. 0 for a door.", u"mm"),
        (u"text", u"op_h", u"Height", u"Opening height", u"mm")]),
    (u"divider",),
    (u"group", u"v_on", u"Vertical bars in the cores", u"Bars in the cores at a set spacing", [
        (u"bar", u"v_bar", u"Bar", u"The bar type of the vertical bars"),
        (u"text", u"v_sp", u"Spacing", u"Maximum spacing between the bars", u"mm"),
        (u"text", u"v_end", u"First bar from wall end", u"Distance from each wall end to its first bar", u"mm"),
        (u"text", u"jamb_off", u"Bar beside an opening", u"Distance from an opening's edge to the bar beside it", u"mm"),
        (u"text", u"v_below", u"Lap below the base", u"How far the bars reach below the wall's base (into the footing). 0 for none.", u"mm"),
        (u"text", u"v_top", u"Stop below the top", u"How far below the top of the wall the bars stop", u"mm"),
        (u"text", u"v_head", u"Stop short of an opening", u"How far the bars over and under an opening stop from its head and sill", u"mm")]),
    (u"divider",),
    (u"group", u"e_on", u"Links at the free wall ends", u"A block end detail: the end bar and a bar near it, with links round the two up the height", [
        (u"text", u"e_gap", u"Second bar from the end bar", u"Distance from the end bar to the second bar the links go round", u"mm"),
        (u"bar", u"e_bar", u"Link bar", u"The bar type of the end links"),
        (u"text", u"e_sp", u"Links every", u"Spacing of the end links up the wall", u"mm")]),
    (u"divider",),
    (u"group", u"h_on", u"Bond beam bars", u"Horizontal bars in bond beam courses, broken at openings", [
        (u"bar", u"h_bar", u"Bar", u"The bar type of the bond beam bars"),
        (u"choice", u"h_count", u"Bars in a beam", u"One bar in the middle of the core, or a pair", COUNT),
        (u"text", u"h_every", u"Beams every", u"Height between bond beams, from the base", u"mm"),
        (u"switch", u"h_top", u"Bond beam in the top course", u"A bond beam in the top course as well"),
        (u"text", u"h_end", u"Stop short of free ends", u"How far a bond bar stops short of a free wall end", u"mm")]),
    (u"divider",),
    (u"group", u"l_on", u"Lintel bars", u"Bars in the course over each opening", [
        (u"bar", u"l_bar", u"Bar", u"The bar type of the lintel bars"),
        (u"choice", u"l_count", u"Bars in a lintel", u"One bar in the middle of the core, or a pair", COUNT),
        (u"text", u"l_bearing", u"Bearing past the jamb", u"How far the lintel bars reach past each side of the opening", u"mm"),
        (u"text", u"l_head", u"Lowest bar over the head", u"Height of the lowest lintel bar above the opening's head", u"mm"),
        (u"text", u"l_gap", u"Between the pair", u"Height between the two lintel bars of a pair", u"mm"),
        (u"switch", u"l_sill", u"Sill bars under windows", u"A bar in the course under each window as well"),
        (u"switch", u"l_link", u"Links round the lintel bars", u"Closed links round the lintel bars, optional"),
        (u"bar", u"lk_bar", u"Link bar", u"The bar type of the lintel links"),
        (u"text", u"lk_sp", u"Links every", u"Spacing of the lintel links along the lintel", u"mm")]),
    (u"divider",),
    (u"group", u"c_on", u"Corner and T-junction bars", u"L-bars lapping the bond beam bars where walls meet", [
        (u"text", u"c_leg", u"Leg length", u"Length of each leg of the L-bar", u"mm")]),
]

LABELS = {"wall_l": u"Length", "wall_h": u"Height", "wall_t": u"Thickness", "op_x": u"Opening position",
          "op_w": u"Opening width", "op_sill": u"Opening sill", "op_h": u"Opening height",
          "v_sp": u"Vertical spacing", "v_end": u"First bar distance", "jamb_off": u"Bar beside an opening",
          "v_below": u"Lap below the base", "v_top": u"Stop below the top", "h_every": u"Bond beam spacing",
          "h_end": u"Stop short of free ends", "l_bearing": u"Lintel bearing", "lk_sp": u"Link spacing", "v_head": u"Stop short of an opening",
          "e_gap": u"Second end bar", "e_sp": u"End link spacing", "l_head": u"Lowest lintel bar",
          "l_gap": u"Lintel pair spacing", "c_leg": u"Corner leg"}
