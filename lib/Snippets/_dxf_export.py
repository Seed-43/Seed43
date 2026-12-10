# -*- coding: utf-8 -*-
"""Export what a Seed43 tool window shows on its drawings as an AutoCAD DXF
(R12, ASCII) so it can be marked up in CAD.

Every drawing canvas of the window becomes one panel of the file, side by
side, titled with its name. Lines, polylines, rectangles, circles and text
come across as they are drawn (1 drawing unit = 1 screen pixel of the
drawing, y up). Layers by role: bars by colour, concrete, opening, dims,
boxes (the little input boxes) and tags (the bar callouts).
"""
import io
import math

import clr
clr.AddReference("PresentationCore")
clr.AddReference("PresentationFramework")
clr.AddReference("WindowsBase")

from System.Windows import Visibility
from System.Windows.Controls import Canvas, TextBlock, TextBox, ComboBox, StackPanel, Border, Grid
from System.Windows.Media import VisualTreeHelper, RotateTransform, SolidColorBrush
from System.Windows.Shapes import Line, Ellipse, Rectangle, Polygon, Polyline

__all__ = ["export_view"]

# ── CONSTANTS ───────────────────────────────────────────────────────────────

# layer -> AutoCAD colour index
LAYERS = [("CONCRETE", 8), ("OPENING", 9), ("BARS-ORANGE", 30), ("BARS-BLUE", 5),
          ("BARS-GREEN", 3), ("BARS-MAGENTA", 6), ("BARS-WHITE", 7), ("BARS-TEAL", 4), ("DIMS", 7), ("BOXES", 2),
          ("TAGS", 2), ("TITLES", 7), ("OTHER", 1), ("MARKUP", 1)]

# known drawing colours (r, g, b) -> layer
INKS = {(0xD9, 0x5F, 0x1E): "BARS-ORANGE", (0x1C, 0x3F, 0x9A): "BARS-BLUE",
        (0xFF, 0xFF, 0xFF): "BARS-WHITE", (0x14, 0xB8, 0xC4): "BARS-TEAL", (0x2E, 0x8B, 0x3D): "BARS-GREEN",
        (0xD6, 0x2A, 0xA0): "BARS-MAGENTA", (0xC4, 0xC6, 0xC8): "CONCRETE",
        (0x3A, 0x40, 0x48): "CONCRETE", (0x2B, 0x30, 0x36): "OPENING"}


# ── HELPERS (private to this file) ──────────────────────────────────────────

def _rgb(brush):
    if isinstance(brush, SolidColorBrush):
        c = brush.Color
        return (c.R, c.G, c.B)
    return None


def _layer_of(rgb, default="DIMS"):
    if rgb is None:
        return default
    if rgb in INKS:
        return INKS[rgb]
    # the darker edge a bar is drawn with (45% of its colour): not exported
    for ink in INKS:
        if INKS[ink].startswith("BARS") and all(abs(int(ink[i] * 0.45) - rgb[i]) <= 2 for i in range(3)):
            return None
    return default


def _num(v, default=0.0):
    return default if v != v else v        # NaN check


class _Dxf(object):
    def __init__(self):
        self.ents = []

    def _add(self, *pairs):
        for code, val in pairs:
            self.ents.append(u"%d\n%s" % (code, val))

    def line(self, layer, x1, y1, x2, y2):
        self._add((0, "LINE"), (8, layer), (10, x1), (20, y1), (30, 0), (11, x2), (21, y2), (31, 0))

    def poly(self, layer, pts, closed=False, width=0.0):
        if len(pts) == 2 and not closed and width < 2.5:
            self.line(layer, pts[0][0], pts[0][1], pts[1][0], pts[1][1])
            return
        self._add((0, "POLYLINE"), (8, layer), (66, 1), (70, 1 if closed else 0))
        if width >= 2.5:
            self._add((40, width), (41, width))
        for x, y in pts:
            self._add((0, "VERTEX"), (8, layer), (10, x), (20, y), (30, 0))
        self._add((0, "SEQEND"), (8, layer))

    def circle(self, layer, cx, cy, r):
        self._add((0, "CIRCLE"), (8, layer), (10, cx), (20, cy), (30, 0), (40, r))

    def text(self, layer, x, y, height, txt, rot=0.0, centre=False):
        txt = unicode(txt).replace(u"\n", u" ")
        self._add((0, "TEXT"), (8, layer), (10, x), (20, y), (30, 0), (40, height), (1, txt),
                  (50, rot))
        if centre:
            self._add((72, 1), (11, x), (21, y), (31, 0), (73, 2))

    def write(self, path):
        out = [u"0\nSECTION\n2\nHEADER\n9\n$ACADVER\n1\nAC1009\n0\nENDSEC",
               u"0\nSECTION\n2\nTABLES\n0\nTABLE\n2\nLTYPE\n70\n1\n0\nLTYPE\n2\nCONTINUOUS\n70\n0\n"
               u"3\nSolid line\n72\n65\n73\n0\n40\n0\n0\nENDTAB",
               u"0\nTABLE\n2\nLAYER\n70\n%d" % len(LAYERS)]
        for name, color in LAYERS:
            out.append(u"0\nLAYER\n2\n%s\n70\n0\n62\n%d\n6\nCONTINUOUS" % (name, color))
        out.append(u"0\nENDTAB\n0\nENDSEC")
        out.append(u"0\nSECTION\n2\nENTITIES")
        out.extend(self.ents)
        out.append(u"0\nENDSEC\n0\nEOF\n")
        with io.open(path, "w", encoding="utf-8", newline="\n") as f:
            f.write(u"\n".join(out))


def _angle(element):
    t = element.RenderTransform
    return t.Angle if isinstance(t, RotateTransform) else 0.0


def _visible(element):
    return element.Visibility == Visibility.Visible


def _text_of(element):
    """The words a callout part shows."""
    if isinstance(element, TextBlock):
        return element.Text
    if isinstance(element, TextBox):
        return element.Text
    if isinstance(element, ComboBox):
        return unicode(element.SelectedItem or u"")
    if isinstance(element, (StackPanel, Border)):
        kids = element.Children if isinstance(element, StackPanel) else [element.Child]
        return u" ".join(t for t in (_text_of(k) for k in kids if k is not None) if t)
    return u""


def _rotated(cx, cy, w, h, angle):
    a = -math.radians(angle)
    out = []
    for dx, dy in ((-w / 2.0, -h / 2.0), (w / 2.0, -h / 2.0), (w / 2.0, h / 2.0), (-w / 2.0, h / 2.0)):
        out.append((cx + dx * math.cos(a) - dy * math.sin(a), cy + dx * math.sin(a) + dy * math.cos(a)))
    return out


def _draw(dxf, canvas, ox, oy, height):
    """One canvas into the file at offset (ox, oy); `height` flips y."""
    def P(x, y):
        return (ox + x, oy + height - y)

    for el in canvas.Children:
        if not _visible(el):
            continue
        left, top = _num(Canvas.GetLeft(el)), _num(Canvas.GetTop(el))
        if isinstance(el, Line):
            layer = _layer_of(_rgb(el.Stroke))
            if layer:
                dxf.poly(layer, [P(el.X1, el.Y1), P(el.X2, el.Y2)], False, el.StrokeThickness)
        elif isinstance(el, Polyline):
            layer = _layer_of(_rgb(el.Stroke))
            if layer:
                dxf.poly(layer, [P(p.X, p.Y) for p in el.Points], False, el.StrokeThickness)
        elif isinstance(el, Polygon):
            layer = _layer_of(_rgb(el.Fill))
            if layer:
                dxf.poly(layer, [P(p.X, p.Y) for p in el.Points], True)
        elif isinstance(el, Rectangle):
            layer = _layer_of(_rgb(el.Fill) or _rgb(el.Stroke), "OTHER")
            if layer:
                dxf.poly(layer, [P(left, top), P(left + el.Width, top), P(left + el.Width, top + el.Height),
                                 P(left, top + el.Height)], True)
        elif isinstance(el, Ellipse):
            layer = _layer_of(_rgb(el.Fill) or _rgb(el.Stroke), "OTHER")
            if layer:
                x, y = P(left + el.Width / 2.0, top + el.Height / 2.0)
                dxf.circle(layer, x, y, el.Width / 2.0)
        elif isinstance(el, TextBlock):
            x, y = P(left, top + el.FontSize)
            dxf.text("DIMS", x, y, el.FontSize * 0.75, el.Text)
        elif isinstance(el, TextBox):
            w, h = el.Width, el.Height
            cx, cy = P(left + w / 2.0, top + h / 2.0)
            ang = _angle(el)
            dxf.poly("BOXES", _rotated(cx, cy, w, h, ang), True)
            dxf.text("BOXES", cx, cy, 9.0, el.Text, -ang, True)
        elif isinstance(el, Border):
            el.Measure(el.DesiredSize)
            w, h = el.DesiredSize.Width, el.DesiredSize.Height
            cx, cy = P(left + w / 2.0, top + h / 2.0)
            dxf.text("DIMS", cx, cy, 9.0, _text_of(el), -_angle(el), True)
        elif isinstance(el, StackPanel):
            w, h = el.ActualWidth, el.ActualHeight
            if w <= 0:
                continue
            x0, y0 = P(left, top + h)
            dxf.poly("TAGS", [(x0, y0), (x0 + w, y0), (x0 + w, y0 + h), (x0, y0 + h)], True)
            dxf.text("TAGS", x0 + w / 2.0, y0 + h / 2.0, 9.0, _text_of(el), 0.0, True)


def _canvases(root, found):
    for i in range(VisualTreeHelper.GetChildrenCount(root)):
        child = VisualTreeHelper.GetChild(root, i)
        if isinstance(child, Canvas) and child.Children.Count > 0 and _visible(child):
            found.append(child)
        _canvases(child, found)
    return found


# ── PUBLIC ──────────────────────────────────────────────────────────────────

def export_view(root, path, title=u""):
    """Write the drawings in `root` (a window's content) to a DXF at `path`.
    Canvases that share a parent (a drawing and its input boxes) share a panel.
    Returns how many panels were written."""
    dxf = _Dxf()
    groups = []
    for canvas in _canvases(root, []):
        parent = VisualTreeHelper.GetParent(canvas)
        for g in groups:
            if g[0] is parent:
                g[1].append(canvas)
                break
        else:
            groups.append((parent, [canvas]))
    ox = 0.0
    for parent, canvases in groups:
        w = max(_num(c.Width, c.ActualWidth) for c in canvases)
        h = max(_num(c.Height, c.ActualHeight) for c in canvases)
        dxf.text("TITLES", ox, h + 24.0, 14.0, u"%s: %s" % (title, canvases[0].Name or u"drawing"))
        for c in canvases:
            _draw(dxf, c, ox, 0.0, h)
        ox += w + 120.0
    dxf.write(path)
    return len(groups)
