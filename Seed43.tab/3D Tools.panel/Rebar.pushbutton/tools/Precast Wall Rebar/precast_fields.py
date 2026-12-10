# -*- coding: utf-8 -*-
"""The left panel of Precast Wall Rebar: what is asked, in order. Used by the
window to fill and read the form, and by the script that writes the XAML."""

PLACE = [(u"centre", u"One layer, in the centre"), (u"faces", u"A layer at each face"),
         (u"front", u"One layer, front face")]
OUTER = [(u"h", u"Horizontal bars outside"), (u"v", u"Vertical bars outside")]
EDGES = [(u"all", u"All four edges"), (u"top_sides", u"Top and sides"), (u"top", u"Top only")]
SIDES = [(u"both", u"Both sides"), (u"left", u"Left side only"), (u"right", u"Right side only")]
COUNT = [(u"2", u"2 inserts"), (u"4", u"4 inserts")]

FIELDS = [
    (u"section", u"Panel (for the drawings)"),
    (u"text", u"wall_l", u"Length", u"Panel length. The drawings use this; Apply sets each picked panel out from its own size.", u"mm"),
    (u"text", u"wall_h", u"Height", u"Panel height", u"mm"),
    (u"text", u"wall_t", u"Thickness", u"Panel thickness", u"mm"),
    (u"group", u"op_on", u"Opening in the drawing", u"Show a window or door opening in the drawings", [
        (u"text", u"op_x", u"From the left edge", u"Distance from the left edge to the opening's left edge", u"mm"),
        (u"text", u"op_w", u"Width", u"Opening width", u"mm"),
        (u"text", u"op_sill", u"Sill height", u"Height of the opening's bottom edge. 0 for a door.", u"mm"),
        (u"text", u"op_h", u"Height", u"Opening height", u"mm")]),
    (u"divider",),
    (u"section", u"Cover"),
    (u"text", u"face_cover", u"Face cover", u"Cover to the faces of the panel", u"mm"),
    (u"text", u"edge_cover", u"Edge cover", u"Cover to the edges of the panel and of openings", u"mm"),
    (u"divider",),
    (u"group", u"m_on", u"Mesh bars", u"Bars both ways over the panel, cut back at openings", [
        (u"choice", u"m_place", u"Placement", u"Where the layers sit across the thickness", PLACE),
        (u"choice", u"m_outer", u"Outer layer", u"Which direction is nearer the face", OUTER),
        (u"bar", u"mh_bar", u"Horizontal bar", u"The bar type of the horizontal bars"),
        (u"text", u"mh_sp", u"Horizontal spacing", u"Maximum spacing between the horizontal bars", u"mm"),
        (u"bar", u"mv_bar", u"Vertical bar", u"The bar type of the vertical bars"),
        (u"text", u"mv_sp", u"Vertical spacing", u"Maximum spacing between the vertical bars", u"mm")]),
    (u"divider",),
    (u"group", u"t_on", u"Opening trim bars", u"Bars round each opening, with diagonals at its corners", [
        (u"bar", u"t_bar", u"Bar", u"The bar type of the trim bars"),
        (u"text", u"t_gap", u"Clear to the opening", u"Gap from the opening's edge to the trim bar", u"mm"),
        (u"text", u"t_ext", u"Extension past corners", u"How far each trim bar reaches past the opening's corner", u"mm"),
        (u"switch", u"t_diag", u"Diagonal bars at corners", u"A diagonal bar across each corner of an opening"),
        (u"text", u"t_dlen", u"Diagonal length", u"Length of each diagonal bar", u"mm")]),
    (u"divider",),
    (u"group", u"e_on", u"Edge bars", u"A bar along the edges of the panel", [
        (u"bar", u"e_bar", u"Bar", u"The bar type of the edge bars"),
        (u"choice", u"e_where", u"Edges", u"Which edges get a bar", EDGES)]),
    (u"divider",),
    (u"group", u"s_on", u"Starter bars", u"Bars projecting below the panel into the base joint", [
        (u"bar", u"s_bar", u"Bar", u"The bar type of the starter bars"),
        (u"text", u"s_sp", u"Spacing", u"Maximum spacing between the starters", u"mm"),
        (u"text", u"s_proj", u"Projection below", u"How far the starters project below the panel", u"mm"),
        (u"text", u"s_embed", u"Embedment in panel", u"How far the starters reach up into the panel", u"mm")]),
    (u"divider",),
    (u"group", u"g_on", u"Joint ligatures", u"Loops projecting from the side edges into the joint", [
        (u"bar", u"g_bar", u"Bar", u"The bar type of the ligatures"),
        (u"choice", u"g_sides", u"Sides", u"Which side edges have ligatures", SIDES),
        (u"text", u"g_sp", u"Spacing", u"Maximum spacing between the ligatures", u"mm"),
        (u"text", u"g_proj", u"Projection", u"How far each loop projects past the edge", u"mm"),
        (u"text", u"g_embed", u"Embedment in panel", u"How far each loop's legs reach into the panel", u"mm")]),
    (u"divider",),
    (u"group", u"k_on", u"Lifting inserts", u"Crossed stiffener bars round each lifting insert in the top edge", [
        (u"choice", u"k_n", u"Inserts", u"Number of lifting inserts, spread along the top", COUNT),
        (u"text", u"k_top", u"Below the top", u"Distance from the top edge down to each insert", u"mm"),
        (u"text", u"k_side", u"From the ends", u"Distance from each end to the outer inserts", u"mm"),
        (u"bar", u"k_bar", u"Stiffener bar", u"The bar type of the stiffener bars"),
        (u"text", u"k_len", u"Stiffener length", u"Length of each stiffener bar", u"mm")]),
]

LABELS = {"wall_l": u"Length", "wall_h": u"Height", "wall_t": u"Thickness", "op_x": u"Opening position",
          "op_w": u"Opening width", "op_sill": u"Opening sill", "op_h": u"Opening height",
          "face_cover": u"Face cover", "edge_cover": u"Edge cover", "mh_sp": u"Horizontal spacing",
          "mv_sp": u"Vertical spacing", "t_gap": u"Trim gap", "t_ext": u"Trim extension",
          "t_dlen": u"Diagonal length", "s_sp": u"Starter spacing", "s_proj": u"Starter projection",
          "s_embed": u"Starter embedment", "g_sp": u"Ligature spacing", "g_proj": u"Ligature projection",
          "g_embed": u"Ligature embedment", "k_top": u"Insert depth", "k_side": u"Insert distance",
          "k_len": u"Stiffener length"}
