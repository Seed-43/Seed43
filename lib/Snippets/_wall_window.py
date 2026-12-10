# -*- coding: utf-8 -*-
"""The window and the pick-and-apply flow shared by the wall reinforcing
tools (Block Wall Rebar, Precast Wall Rebar).

A tool supplies a field list (what goes in the left panel: text boxes, bar
lists, choices and switches), an engine (layouts, numbers, layout(),
reinforce(), remove_bars()) and a XAML file made from the same field list.
This module fills and reads the form by that list, refreshes the drawings
and calculations through the tool's hooks, and runs the Apply and Remove
buttons (pick walls, one transaction, one undo).

A tool's window subclass sets: XAML, FIELDS, ENGINE, SETTINGS, TITLE,
SCRIPT_DIR, BASE_DEFAULTS, and overrides preview_extra(), draw() and calc().
"""
import io
import json
import os.path as op

import clr
clr.AddReference("PresentationFramework")
clr.AddReference("PresentationCore")
clr.AddReference("WindowsBase")

from System.IO import FileStream, FileMode, FileAccess
import math

from System.Windows import (Visibility, HorizontalAlignment, VerticalAlignment, FontWeights, Point,
                            Size, Thickness, LogicalTreeHelper)
from System.Windows.Markup import XamlReader
from System.Windows.Media import (SolidColorBrush, Color, DoubleCollection, PenLineCap, PointCollection,
                                  RotateTransform, Visual, VisualTreeHelper)
from System.Windows.Shapes import Line, Ellipse, Rectangle, Polygon, Polyline
from System.Windows.Controls import (Border, Canvas, TextBlock, TextBox, ComboBox, ComboBoxItem, StackPanel,
                                     Orientation)
from System.Windows.Controls.Primitives import TextBoxBase, ButtonBase, ScrollBar
from System.Windows.Input import Keyboard, FocusManager

from pyrevit import revit, DB, forms
from Autodesk.Revit.UI.Selection import ObjectType, ISelectionFilter
from Autodesk.Revit.Exceptions import OperationCanceledException
from Autodesk.Revit.DB.Structure import RebarBarType, RebarHostData

from Snippets import _dialogs as dlg
from Snippets._icons import set_header_icon
from Snippets.seed43_theme import apply_seed43_palette, apply_seed43_dimensions

__all__ = ["WallWindow", "EditMixin", "dim_line", "dim_outside", "ext_line", "arrow", "flat_fields", "load_settings", "save_settings", "run_action",
           "line", "rect", "dot", "label", "OUTLINE", "CONCRETE", "INK_A", "INK_B", "INK_C",
           "INK_D", "INK_LINK", "INK_MESH", "OPENING", "bar_line", "bar_path", "ring", "bar_dot", "PlanCut"]

# ── CONSTANTS ───────────────────────────────────────────────────────────────

STYLES_XAML = op.join(op.dirname(op.abspath(dlg.__file__)), u"Seed43Styles.xaml")

# bars in the drawings, on concrete grey in either theme
INK_A = SolidColorBrush(Color.FromRgb(0xD9, 0x5F, 0x1E))      # warm
INK_B = SolidColorBrush(Color.FromRgb(0x1C, 0x3F, 0x9A))      # dark blue: trimmers, reentrant bars
INK_C = SolidColorBrush(Color.FromRgb(0x2E, 0x8B, 0x3D))      # green
INK_D = SolidColorBrush(Color.FromRgb(0xD6, 0x2A, 0xA0))      # magenta: bars that project out of the element
INK_LINK = SolidColorBrush(Color.FromRgb(0xFF, 0xFF, 0xFF))   # links, ties, stirrups
INK_MESH = SolidColorBrush(Color.FromRgb(0x14, 0xB8, 0xC4))   # mesh
CONCRETE = SolidColorBrush(Color.FromRgb(0xC4, 0xC6, 0xC8))
OUTLINE = SolidColorBrush(Color.FromRgb(0x3A, 0x40, 0x48))
OPENING = SolidColorBrush(Color.FromRgb(0x2B, 0x30, 0x36))


# ── HELPERS ─────────────────────────────────────────────────────────────────

def flat_fields(fields):
    """The fields of a field list with the groups opened out:
    [(kind, key, ...)] for kinds text, bar, choice, switch."""
    out = []
    for f in fields:
        if f[0] == u"group":
            out.append((u"switch", f[1]))
            out.extend(flat_fields(f[4]))
        elif f[0] in (u"text", u"bar", u"choice", u"switch"):
            out.append(f)
    return out


def load_settings(path):
    try:
        with io.open(path, "r", encoding="utf-8") as f:
            return json.loads(f.read())
    except Exception:
        return {}


def save_settings(path, data):
    try:
        with io.open(path, "w", encoding="utf-8") as f:
            f.write(unicode(json.dumps(data, indent=2)))
    except Exception:
        pass


def _name(element):
    return DB.Element.Name.GetValue(element)


def line(canvas, brush, x1, y1, x2, y2, thick=1.5, dash=None):
    ln = Line()
    ln.X1, ln.Y1, ln.X2, ln.Y2 = x1, y1, x2, y2
    ln.Stroke = brush
    ln.StrokeThickness = thick
    ln.StrokeStartLineCap = PenLineCap.Round
    ln.StrokeEndLineCap = PenLineCap.Round
    if dash:
        ln.StrokeDashArray = DoubleCollection(dash)
    canvas.Children.Add(ln)


def rect(canvas, x0, y0, x1, y1, fill=None, edge=None):
    r = Rectangle()
    r.Width, r.Height = abs(x1 - x0), abs(y1 - y0)
    r.Fill = fill or CONCRETE
    r.Stroke = edge or OUTLINE
    r.StrokeThickness = 1.5
    Canvas.SetLeft(r, min(x0, x1))
    Canvas.SetTop(r, min(y0, y1))
    canvas.Children.Add(r)


def dot(canvas, brush, cx, cy, d):
    e = Ellipse()
    e.Width = e.Height = max(d, 3.0)
    e.Fill = brush
    Canvas.SetLeft(e, cx - e.Width / 2.0)
    Canvas.SetTop(e, cy - e.Height / 2.0)
    canvas.Children.Add(e)


def _edge_of(ink):
    c = ink.Color
    return SolidColorBrush(Color.FromRgb(int(c.R * 0.45), int(c.G * 0.45), int(c.B * 0.45)))


def bar_line(canvas, ink, x1, y1, x2, y2, width=4.0):
    """A bar seen along its length, as on the stair drawings: its colour with
    a darker edge."""
    line(canvas, _edge_of(ink), x1, y1, x2, y2, width + 2.2)
    line(canvas, ink, x1, y1, x2, y2, width)


def ring(canvas, brush, cx, cy, d=9.0):
    """An open circle: marks a bar a spacing line passes through."""
    e = Ellipse()
    e.Width = e.Height = d
    e.Stroke = brush
    e.StrokeThickness = 1.0
    Canvas.SetLeft(e, cx - d / 2.0)
    Canvas.SetTop(e, cy - d / 2.0)
    canvas.Children.Add(e)


def bar_path(canvas, ink, pts, width=3.0, radius=4.0):
    """A bent bar seen from the side: a path through `pts` with rounded
    bends, drawn like bar_line (its colour with a darker edge)."""
    out = [pts[0]]
    for i in range(1, len(pts) - 1):
        (x0, y0), (x1, y1), (x2, y2) = pts[i - 1], pts[i], pts[i + 1]
        d1, d2 = math.hypot(x1 - x0, y1 - y0) or 1.0, math.hypot(x2 - x1, y2 - y1) or 1.0
        r = min(radius, d1 / 2.0, d2 / 2.0)
        a = (x1 + (x0 - x1) / d1 * r, y1 + (y0 - y1) / d1 * r)
        b = (x1 + (x2 - x1) / d2 * r, y1 + (y2 - y1) / d2 * r)
        for j in range(7):
            t = j / 6.0
            out.append(((1 - t) ** 2 * a[0] + 2 * t * (1 - t) * x1 + t * t * b[0],
                        (1 - t) ** 2 * a[1] + 2 * t * (1 - t) * y1 + t * t * b[1]))
    out.append(pts[-1])
    for w, brush in ((width + 2.2, _edge_of(ink)), (width, ink)):
        for (xa, ya), (xb, yb) in zip(out, out[1:]):
            line(canvas, brush, xa, ya, xb, yb, w)


def bar_dot(canvas, ink, cx, cy, d):
    """A bar seen end on: a solid dot with a darker edge."""
    d = max(d, 7.0)
    e = Ellipse()
    e.Width = e.Height = d
    e.Fill = ink
    e.Stroke = _edge_of(ink)
    e.StrokeThickness = 1.2
    Canvas.SetLeft(e, cx - d / 2.0)
    Canvas.SetTop(e, cy - d / 2.0)
    canvas.Children.Add(e)


class PlanCut(object):
    """A plan of a wall cut to the parts that matter (the wall's end, the
    opening's edge), each part enlarged to the same scale and joined by a
    break mark. `windows` is [(x0, x1)] in the wall's mm, left to right."""

    def __init__(self, canvas, windows, left, total, gap, cy):
        self.canvas, self.cy = canvas, cy
        self.windows = windows
        span = sum(b - a for a, b in windows)
        self.k = (total - gap * (len(windows) - 1)) / float(span)
        self.px = []
        x = left
        for a, b in windows:
            self.px.append((x, x + (b - a) * self.k))
            x += (b - a) * self.k + gap

    def X(self, x):
        for (a, b), (p0, p1) in zip(self.windows, self.px):
            if a - 1e-6 <= x <= b + 1e-6:
                return p0 + (x - a) * self.k
        best = min(range(len(self.windows)),
                   key=lambda i: min(abs(x - self.windows[i][0]), abs(x - self.windows[i][1])))
        a, b = self.windows[best]
        p0, p1 = self.px[best]
        return p0 if x < a else p1

    def Y(self, y):
        return self.cy - y * self.k

    def inside(self, x):
        return any(a - 1e-6 <= x <= b + 1e-6 for a, b in self.windows)

    def pieces(self, xa, xb):
        """The parts of a run xa..xb that show: [(px from, px to)]."""
        out = []
        for (a, b), (p0, _p1) in zip(self.windows, self.px):
            lo, hi = max(xa, a), min(xb, b)
            if hi - lo > 1e-6:
                out.append((p0 + (lo - a) * self.k, p0 + (hi - a) * self.k))
        return out

    def body(self, thickness, cut_left=False, cut_right=True):
        """The concrete in each part, with a break mark on each cut side."""
        yt, yb = self.Y(thickness / 2.0), self.Y(-thickness / 2.0)
        n = len(self.windows)
        for i, (p0, p1) in enumerate(self.px):
            self.piece(p0, p1, yt, yb, i > 0 or cut_left, i < n - 1 or cut_right)
        return yt, yb

    SLANT = 6.0

    def piece(self, p0, p1, yt, yb, cut_l, cut_r):
        """The concrete of one part. A cut end is slanted and marked with a
        white line past it, so two parts read as one wall with a piece taken out."""
        s = self.SLANT
        xl0, xl1 = (p0 - s, p0 + s) if cut_l else (p0, p0)       # the left edge, top then bottom
        xr0, xr1 = (p1 - s, p1 + s) if cut_r else (p1, p1)
        body = Polygon()
        body.Points = PointCollection([Point(xl0, yt), Point(xr0, yt), Point(xr1, yb), Point(xl1, yb)])
        body.Fill = CONCRETE
        body.Stroke = OUTLINE
        body.StrokeThickness = 1.5
        self.canvas.Children.Add(body)
        for cut, xa, xb in ((cut_l, xl0, xl1), (cut_r, xr0, xr1)):
            if cut:
                dx = (xb - xa) / (yb - yt) * 4.0
                line(self.canvas, INK_LINK, xa - dx, yt - 4.0, xb + dx, yb + 4.0, 1.6)


def arrow(canvas, ink, px, py, ux, uy, size=11.0, half=3.6):
    """A filled arrowhead with its point on (px, py), pointing along (ux, uy)."""
    bx, by = px - ux * size, py - uy * size
    head = Polygon()
    head.Points = PointCollection([Point(px, py), Point(bx - uy * half, by + ux * half),
                                   Point(bx + uy * half, by - ux * half)])
    head.Fill = ink
    canvas.Children.Add(head)


def _thin(canvas, ink, x1, y1, x2, y2, opacity=0.95):
    ln = Line()
    ln.X1, ln.Y1, ln.X2, ln.Y2 = x1, y1, x2, y2
    ln.Stroke = ink
    ln.StrokeThickness = 1.0
    ln.Opacity = opacity
    canvas.Children.Add(ln)


def dim_line(canvas, ink, x1, y1, x2, y2):
    """A dimension line, CAD style: thin line, a filled arrowhead at each end."""
    _thin(canvas, ink, x1, y1, x2, y2)
    length = math.hypot(x2 - x1, y2 - y1)
    if length < 2.0:
        return
    ux, uy = (x2 - x1) / length, (y2 - y1) / length
    size = min(12.0, length * 0.45)
    arrow(canvas, ink, x1, y1, -ux, -uy, size, size * 0.3)
    arrow(canvas, ink, x2, y2, ux, uy, size, size * 0.3)


def dim_outside(canvas, ink, x1, y1, x2, y2):
    """A small dimension: arrows coming in from outside each end."""
    _thin(canvas, ink, x1, y1, x2, y2)
    run = math.hypot(x2 - x1, y2 - y1) or 1.0
    for px, py, ux, uy in ((x1, y1, (x2 - x1) / run, (y2 - y1) / run),
                           (x2, y2, (x1 - x2) / run, (y1 - y2) / run)):
        _thin(canvas, ink, px - ux * 14.0, py - uy * 14.0, px, py)
        arrow(canvas, ink, px, py, ux, uy, 9.0, 3.0)


def ext_line(canvas, ink, x1, y1, x2, y2):
    _thin(canvas, ink, x1, y1, x2, y2, 0.5)


def label(canvas, text, x, y, brush=None, size=10):
    tb = TextBlock()
    tb.Text = text
    tb.FontSize = size
    tb.Foreground = brush or OUTLINE
    Canvas.SetLeft(tb, x)
    Canvas.SetTop(tb, y)
    canvas.Children.Add(tb)


# ── INPUTS ON THE DRAWINGS ──────────────────────────────────────────────────

class Figures(object):
    """Shared by the rebar windows with boxes on their drawings: a box never
    lands on another one, and the member's own sizes can be shown as words."""

    STATIC = {}                 # editor key -> word drawn in its place

    def begin_figures(self):
        self._rects = []            # (canvas, x0, y0, x1, y1) of boxes placed so far

    def end_figures(self, placed):
        for key, tag in getattr(self, "_figures", {}).items():
            if key not in placed:
                tag.Visibility = Visibility.Collapsed

    def place_box(self, key, box, cx, cy, angle, placed):
        """Where a drawing box goes: slid clear of the others. Returns the
        centre to use, or None when the key is a word and has been drawn."""
        vertical = abs(angle) > 45.0
        w, h = (box.Height, box.Width) if vertical else (box.Width, box.Height)
        canvas = box.Parent
        cx, cy = self._free_spot(canvas, cx, cy, w, h, not vertical)
        self._rects.append((canvas, cx - w / 2.0, cy - h / 2.0, cx + w / 2.0, cy + h / 2.0))
        if key in self.STATIC:
            self._figure(key, canvas, cx, cy, angle)
            box.Visibility = Visibility.Collapsed
            placed.add(key)
            return None
        return cx, cy

    def _free_spot(self, canvas, cx, cy, w, h, along_x):
        """The nearest spot to (cx, cy), sliding along the dimension, where a
        box w x h touches no box already placed on this canvas."""
        step = (w if along_x else h) + 4.0
        for n in (0, 1, -1, 2, -2, 3, -3):
            x = cx + (n * step if along_x else 0.0)
            y = cy + (0.0 if along_x else n * step)
            hit = False
            for c, x0, y0, x1, y1 in self._rects:
                if (c is canvas and abs(x - (x0 + x1) / 2.0) < (w + x1 - x0) / 2.0 + 2.0
                        and abs(y - (y0 + y1) / 2.0) < (h + y1 - y0) / 2.0 + 2.0):
                    hit = True
                    break
            if not hit:
                return x, y
        return cx, cy

    def _figure(self, key, canvas, cx, cy, angle):
        """A dimension that is only shown, not edited: its figure on a plain tag."""
        tag = self._figures_get(key)
        if tag is None:
            tag = Border()
            tag.Background = self.TryFindResource("BrushCardBg")
            tag.Padding = Thickness(3, 1, 3, 1)
            tb = TextBlock()
            tb.FontSize = 12
            tb.Foreground = self.TryFindResource("BrushTextPrimary")
            tag.Child = tb
            canvas.Children.Add(tag)
            self._figures[key] = tag
        tag.Child.Text = self.STATIC[key]
        tag.Measure(Size(200.0, 40.0))
        Canvas.SetLeft(tag, cx - tag.DesiredSize.Width / 2.0)
        Canvas.SetTop(tag, cy - tag.DesiredSize.Height / 2.0)
        tag.RenderTransformOrigin = Point(0.5, 0.5)
        tag.RenderTransform = RotateTransform(angle)
        tag.Visibility = Visibility.Visible

    def _figures_get(self, key):
        if not hasattr(self, "_figures"):
            self._figures = {}
        return self._figures.get(key)


class EditMixin(Figures):
    """Small input boxes on the drawings, kept in step with the panel's own
    boxes: a dimension box sits on each editable dimension, and a callout
    (a leader to a bar, then bar lists and number boxes) names each bar group.
    The window lists them: EDITORS is (key, panel text box name, edit canvas
    name) and CALLOUTS is (key, edit canvas name, parts) with parts of
    ("num", panel text box name), ("bar", panel list name), ("w", words) or
    ("br",). draw() places them with place_editor() and callout()."""

    EDITORS = ()
    CALLOUTS = ()
    _syncing = False

    # --- building ---
    def _number_box(self, key, source, width=38):
        box = TextBox()
        box.Style = self.TryFindResource("TextBoxStyle")
        box.Tag = key
        box.Width = width
        box.Height = 20
        box.FontSize = 12
        box.Padding = Thickness(0)
        box.HorizontalContentAlignment = HorizontalAlignment.Center
        box.ToolTip = getattr(self, source).ToolTip
        box.TextChanged += self._editor_handler(key, source)
        box.GotKeyboardFocus += self._editor_focused
        box.LostKeyboardFocus += self._editor_left
        box.PreviewMouseLeftButtonDown += self._select_on_click
        self._sources[key] = source
        return box

    def _build_editors(self):
        """One small input box for each editable dimension and one group for
        each callout, made once and moved by every redraw."""
        self._editors, self._sources = {}, {}
        self._figures = {}
        for key, source, canvas_name in self.EDITORS:
            box = self._number_box(key, source)
            box.Visibility = Visibility.Collapsed
            getattr(self, canvas_name).Children.Add(box)
            self._editors[key] = box
        self._callouts, self._callout_parts = {}, {}
        ink = self.TryFindResource("BrushTextPrimary")
        for key, canvas_name, parts in self.CALLOUTS:
            group = StackPanel()
            row = StackPanel()
            row.Orientation = Orientation.Horizontal
            group.Children.Add(row)
            synced = []
            for i, part in enumerate(parts):
                kind = part[0]
                if kind == "br":
                    row = StackPanel()
                    row.Orientation = Orientation.Horizontal
                    row.Margin = Thickness(0, 2, 0, 0)
                    group.Children.Add(row)
                elif kind == "w":
                    tb = TextBlock()
                    tb.Text = part[1]
                    tb.FontSize = 11
                    tb.FontWeight = FontWeights.SemiBold
                    tb.Foreground = ink
                    tb.VerticalAlignment = VerticalAlignment.Center
                    tb.Margin = Thickness(3, 0, 3, 0)
                    row.Children.Add(tb)
                elif kind == "bar":
                    combo = ComboBox()
                    combo.Style = self.TryFindResource("ComboBoxStyle")
                    combo.Width = 66
                    combo.Height = 22
                    combo.FontSize = 11
                    combo.ToolTip = u"The bar (the same as in the panel)"
                    combo.SelectionChanged += self._callout_bar_handler(part[1])
                    row.Children.Add(combo)
                    synced.append(("bar", combo, part[1]))
                else:
                    box = self._number_box(key + "_%d" % i, part[1], part[2] if len(part) > 2 else 40)
                    row.Children.Add(box)
                    synced.append(("num", box, part[1]))
            group.Visibility = Visibility.Collapsed
            getattr(self, canvas_name).Children.Add(group)
            self._callouts[key] = group
            self._callout_parts[key] = synced

    # --- keeping the boxes in step ---
    def _callout_bar_handler(self, source):
        def changed(sender, args):
            if not self._syncing and sender.SelectedIndex >= 0:
                getattr(self, source).SelectedIndex = sender.SelectedIndex
        return changed

    def _sync_callout(self, key):
        self._syncing = True
        try:
            for kind, control, src in self._callout_parts[key]:
                source = getattr(self, src)
                if kind == "bar":
                    if control.Items.Count != source.Items.Count:
                        control.Items.Clear()
                        for item in source.Items:
                            control.Items.Add(item)
                    if not control.IsDropDownOpen and control.SelectedIndex != source.SelectedIndex:
                        control.SelectedIndex = source.SelectedIndex
                elif not control.IsKeyboardFocused and control.Text != source.Text:
                    control.Text = source.Text
        finally:
            self._syncing = False

    def _editor_handler(self, key, source):
        def changed(sender, args):
            if not self._syncing:
                getattr(self, source).Text = sender.Text
        return changed

    def _editor_focused(self, sender, args):
        sender.SelectAll()

    def _select_on_click(self, sender, args):
        if not sender.IsKeyboardFocusWithin:
            sender.Focus()
            args.Handled = True

    def _editor_left(self, sender, args):
        self._update()

    def _click_off(self, sender, args):
        """A click on empty space takes the keyboard focus off a drawing box."""
        element = args.OriginalSource
        while element is not None:
            if isinstance(element, (TextBoxBase, ComboBox, ComboBoxItem, ButtonBase, ScrollBar)):
                return
            if isinstance(element, Visual):
                element = VisualTreeHelper.GetParent(element)
            else:
                element = LogicalTreeHelper.GetParent(element)
        Keyboard.ClearFocus()
        FocusManager.SetFocusedElement(self, self)
        Keyboard.Focus(self)

    # --- placing, from draw() ---
    def begin_draw(self):
        self._placed, self._shown = set(), set()
        self.begin_figures()

    def end_draw(self):
        for key, box in self._editors.items():
            if key not in self._placed:
                box.Visibility = Visibility.Collapsed
        for key, tag in self._figures.items():
            if key not in self._placed:
                tag.Visibility = Visibility.Collapsed
        for key, group in self._callouts.items():
            if key not in self._shown:
                group.Visibility = Visibility.Collapsed

    def hide_editors(self):
        for box in list(self._editors.values()) + list(self._callouts.values()) + list(self._figures.values()):
            box.Visibility = Visibility.Collapsed

    def place_editor(self, key, cx, cy, angle=0.0):
        box = self._editors[key]
        spot = self.place_box(key, box, cx, cy, angle, self._placed)
        if spot is None:
            return
        cx, cy = spot
        Canvas.SetLeft(box, cx - box.Width / 2.0)
        Canvas.SetTop(box, cy - box.Height / 2.0)
        box.RenderTransformOrigin = Point(0.5, 0.5)
        box.RenderTransform = RotateTransform(angle)
        box.Visibility = Visibility.Visible
        text = getattr(self, self._sources[key]).Text
        if not box.IsKeyboardFocused and box.Text != text:
            self._syncing = True
            try:
                box.Text = text
            finally:
                self._syncing = False
        self._placed.add(key)

    def callout_column(self, canvas, picks, col, top, step, stop=2.0, side=1, limit=None):
        """Callouts for picks [(key, ax, ay)] stacked down a column at x=col
        from y=top. The order down the column is the one with the shortest
        leaders in all, which leaves no two leaders crossing."""
        picks = sorted(picks, key=lambda p: p[2])
        slots = [top + i * step for i in range(len(picks))]
        if limit is not None and slots and slots[-1] > limit:
            step = max((limit - top) / float(len(picks) - 1), 24.0)
            slots = [top + i * step for i in range(len(picks))]

        def cross(a, b, c, d):
            def side_of(p, q, r):
                return (q[0] - p[0]) * (r[1] - p[1]) - (q[1] - p[1]) * (r[0] - p[0])
            return (side_of(a, b, c) * side_of(a, b, d) < 0 and side_of(c, d, a) * side_of(c, d, b) < 0)

        order = list(picks)
        changed = True
        while changed:
            changed = False
            for i in range(len(order)):
                for j in range(i + 1, len(order)):
                    pi, pj = order[i], order[j]
                    if cross((pi[1], pi[2]), (col, slots[i]), (pj[1], pj[2]), (col, slots[j])):
                        order[i], order[j] = pj, pi
                        changed = True
        for (key, ax, ay), ey in zip(order, slots):
            self.callout(key, canvas, ax, ay, col, ey, stop, side)

    def callout_elbows(self, canvas, picks, col, top, step, stop=2.0, drop=34.0):
        """Callouts with square leaders: level from the words, then straight
        down onto the bar. picks are [(key, ax, ay, flat)]; a flat pick sits at
        the bar's own height and its leader runs straight in. Down the column
        the order is the bars' own order, top to bottom."""
        ey = top - step
        for key, ax, ay, flat in sorted(picks, key=lambda p: p[2]):
            want = ay if flat else ay - drop
            ey = max(ey + step, want)
            self.callout(key, canvas, ax, ay, col, ey, stop, 1, True)

    def callout_at(self, key, canvas, left, mid_y):
        """A callout's words and boxes with no leader, left edge at `left`
        and the first row centred on `mid_y` (a detail SVG draws its own leaders)."""
        group = self._callouts[key]
        self._sync_callout(key)
        group.Visibility = Visibility.Visible
        group.Measure(Size(1000.0, 200.0))
        Canvas.SetLeft(group, left)
        first_row = group.Children[0]
        first_row.Measure(Size(1000.0, 200.0))
        Canvas.SetTop(group, mid_y - first_row.DesiredSize.Height / 2.0)
        self._shown.add(key)

    def callout(self, key, canvas, ax, ay, ex, ey, stop=0.0, side=1, elbow=False):
        """A leader from the bar (arrowhead on it) to (ex, ey), a short level
        tail and the words, which hold the panel's lists and boxes. With
        `elbow` the leader runs level from the words, then straight down."""
        group = self._callouts[key]
        self._sync_callout(key)
        group.Visibility = Visibility.Visible
        group.Measure(Size(1000.0, 200.0))
        width = group.DesiredSize.Width
        ink = self.TryFindResource("BrushTextPrimary")
        if elbow and abs(ey - ay) > 6.0:
            ux, uy = 0.0, (1.0 if ey > ay else -1.0)
            ay = ay + uy * stop
            bend = [Point(ax, ay), Point(ax, ey)]
        else:
            elbow = False
            reach = math.hypot(ex - ax, ey - ay) or 1.0
            ux, uy = (ex - ax) / reach, (ey - ay) / reach
            ax, ay = ax + ux * stop, ay + uy * stop
            bend = [Point(ax, ay)]
        tail = ex + side * 12.0
        leader = Polyline()
        leader.Points = PointCollection(bend + [Point(ex, ey), Point(tail, ey)])
        leader.Stroke = ink
        leader.StrokeThickness = 1
        canvas.Children.Add(leader)
        arrow(canvas, ink, ax, ay, -ux, -uy, 10.0, 3.6)
        Canvas.SetLeft(group, tail + 3.0 if side > 0 else tail - 3.0 - width)
        first_row = group.Children[0]
        first_row.Measure(Size(1000.0, 200.0))
        Canvas.SetTop(group, ey - first_row.DesiredSize.Height / 2.0)
        self._shown.add(key)


# ── WINDOW ──────────────────────────────────────────────────────────────────

class WallWindow(EditMixin, forms.WPFWindow):
    """A wall reinforcing dialogue. Picks hide it; it comes back after."""

    # --- what a tool sets ---
    XAML = None
    FIELDS = ()
    ENGINE = None
    SETTINGS = None
    SCRIPT_DIR = None
    BASE_DEFAULTS = {}
    CANVASES = ()                       # names of the canvases to clear on an error
    CALC_NAMES = ()                     # names of the calculation text blocks

    # Class level, not just set in __init__: the XAML's own Text values fire
    # TextChanged while the window is still loading, before __init__ runs on.
    _ready = False
    _updating = False

    # --- construction ---
    def __init__(self):
        forms.WPFWindow.__init__(self, self.XAML)
        stream = FileStream(STYLES_XAML, FileMode.Open, FileAccess.Read)
        try:
            self.Resources.MergedDictionaries.Add(XamlReader.Load(stream))
        finally:
            stream.Close()
        apply_seed43_palette(self, self.SCRIPT_DIR)
        apply_seed43_dimensions(self, self.SCRIPT_DIR)
        set_header_icon(self, self.SCRIPT_DIR)
        self.action = None
        self._build_editors()
        self.PreviewMouseDown += self._click_off
        self._flat = flat_fields(self.FIELDS)
        self._bar_types = sorted(DB.FilteredElementCollector(revit.doc).OfClass(RebarBarType),
                                 key=lambda b: (b.BarNominalDiameter, _name(b)))
        self._layouts = self.ENGINE.layout_names()
        for _k, n in self._layouts:
            self.layout_cb.Items.Add(n)
        for f in self._flat:
            if f[0] == u"bar":
                cb = getattr(self, f[1] + "_cb")
                for b in self._bar_types:
                    cb.Items.Add(_name(b))
        self._apply_settings(load_settings(self.SETTINGS))

    # --- filling the form ---
    def _full(self, s):
        """A settings dict with everything filled: the window's defaults, the
        layout's own defaults over them, then `s`."""
        data = dict(self.BASE_DEFAULTS)
        key = s.get("layout", data.get("layout"))
        data.update(self.ENGINE.layout_info(key)[-1])
        data.update(s)
        return data

    def _apply_settings(self, s):
        """Put a settings dict (as settings() makes) into the form. Anything
        missing takes the layout's default."""
        s = self._full(s)
        self._ready = False
        try:
            keys = [k for k, _n in self._layouts]
            self.layout_cb.SelectedIndex = keys.index(s["layout"]) if s.get("layout") in keys else 0
            for f in self._flat:
                kind, key = f[0], f[1]
                if kind == u"text":
                    getattr(self, key + "_tb").Text = unicode(s.get(key, u""))
                elif kind == u"bar":
                    cb = getattr(self, key + "_cb")
                    names = [unicode(i) for i in cb.Items]
                    cb.SelectedIndex = names.index(s[key]) if s.get(key) in names else (0 if names else -1)
                elif kind == u"choice":
                    values = [v for v, _l in f[4]]
                    getattr(self, key + "_cb").SelectedIndex = (
                        values.index(s[key]) if s.get(key) in values else 0)
                elif kind == u"switch":
                    getattr(self, key + "_cb").IsChecked = bool(s.get(key))
            if not self._bar_types:
                self.apply_btn.IsEnabled = False
        finally:
            self._ready = True
        self._update()

    def settings(self):
        """Everything in the form, as strings and flags (what is saved)."""
        s = {"layout": self.layout_key()}
        for f in self._flat:
            kind, key = f[0], f[1]
            if kind == u"text":
                s[key] = getattr(self, key + "_tb").Text or u""
            elif kind == u"bar":
                s[key] = unicode(getattr(self, key + "_cb").SelectedItem or u"")
            elif kind == u"choice":
                values = [v for v, _l in f[4]]
                i = getattr(self, key + "_cb").SelectedIndex
                s[key] = values[i] if 0 <= i < len(values) else values[0]
            elif kind == u"switch":
                s[key] = bool(getattr(self, key + "_cb").IsChecked)
        return s

    def layout_key(self):
        i = self.layout_cb.SelectedIndex
        return self._layouts[i][0] if 0 <= i < len(self._layouts) else self._layouts[0][0]

    def layout_changed(self, sender, args):
        """A new layout: its standard bars, keeping the wall typed for the drawings."""
        if not self._ready:
            return
        keep = dict((k, v) for k, v in self.settings().items() if k in self.KEEP_ON_LAYOUT)
        keep["layout"] = self.layout_key()
        self._apply_settings(keep)

    KEEP_ON_LAYOUT = ()

    def reset_clicked(self, sender, args):
        self._apply_settings({"layout": self.layout_key()})

    # --- reading the form ---
    def _num(self, key, label):
        try:
            return float((getattr(self, key + "_tb").Text or u"").strip())
        except ValueError:
            raise ValueError(u"{0} is not a number.".format(label))

    def options(self):
        """The form as engine options (numbers in mm, Revit bar types).
        Raises ValueError."""
        o = {"layout": self.layout_key()}
        labels = self.LABELS
        for f in self._flat:
            kind, key = f[0], f[1]
            if kind == u"text":
                o[key] = self._num(key, labels.get(key, key))
            elif kind == u"bar":
                i = getattr(self, key + "_cb").SelectedIndex
                o[key] = self._bar_types[i] if 0 <= i < len(self._bar_types) else None
            elif kind == u"choice":
                values = [v for v, _l in f[4]]
                i = getattr(self, key + "_cb").SelectedIndex
                o[key] = values[i] if 0 <= i < len(values) else values[0]
            elif kind == u"switch":
                o[key] = bool(getattr(self, key + "_cb").IsChecked)
        self.check(o)
        return o

    LABELS = {}

    def check(self, o):
        """A tool's own checks on the options; raise ValueError."""

    def preview(self):
        """(options, numbers, plan) for the drawings and the calculations,
        with the wall typed in the panel. Raises ValueError."""
        if not self._bar_types:
            raise ValueError(u"No rebar bar types here. Rebar tools need a project (not a family) with bar types: use Rebar Settings, Load NZ Rebar Sizes.")
        opts = self.options()
        o = self.ENGINE.numbers(opts)
        o.update(self.preview_extra(opts))
        return opts, o, self.ENGINE.layout(o)

    def preview_extra(self, opts):
        """The wall for the drawings: L, H, T, openings, joins."""
        return {}

    # --- refreshing ---
    def inputs_changed(self, sender, args):
        self._update()

    def _update(self):
        if not self._ready or self._updating:
            return
        self._updating = True
        try:
            self._refresh()
        finally:
            self._updating = False

    def _refresh(self):
        try:
            opts, o, plan = self.preview()
        except ValueError as err:
            self.status_tb.Text = unicode(err)
            self.note_tb.Text = unicode(err)
            self.apply_btn.IsEnabled = False
            for name in self.CANVASES:
                getattr(self, name).Children.Clear()
            self.hide_editors()
            for name in self.CALC_NAMES:
                getattr(self, name).Text = u""
            return
        self.status_tb.Text = u""
        self.note_tb.Text = u""
        self.apply_btn.IsEnabled = bool(self._bar_types)
        self.begin_draw()
        self.draw(opts, o, plan)
        self.end_draw()
        self.calc(opts, o, plan)

    def draw(self, opts, o, plan):
        """Redraw the canvases."""

    def calc(self, opts, o, plan):
        """Fill the calculation text blocks."""

    # --- buttons: each pick hides the window and is done by run_action() ---
    def _hide_for(self, action):
        self.action = action
        self.Hide()

    def apply_clicked(self, sender, args):
        self._hide_for("apply")

    def remove_clicked(self, sender, args):
        self._hide_for("remove")

    def close_clicked(self, sender, args):
        self.action = None
        self.Close()


# ── PICKING AND APPLYING ────────────────────────────────────────────────────

class _WallFilter(ISelectionFilter):
    """Walls that can host rebar."""

    def AllowElement(self, element):
        if not isinstance(element, DB.Wall):
            return False
        data = RebarHostData.GetRebarHostData(element)
        return data is not None and data.IsValidHost()

    def AllowReference(self, reference, position):
        return False


def _pick(uidoc, doc, prompt):
    with forms.WarningBar(title=prompt):
        refs = uidoc.Selection.PickObjects(ObjectType.Element, _WallFilter(), prompt)
    return [doc.GetElement(r) for r in refs]


def _apply(window, engine, title, prompt):
    doc, uidoc = revit.doc, revit.uidoc
    opts = window.options()
    hosts = _pick(uidoc, doc, prompt)
    if not hosts:
        return False
    frames = [(h, engine.read_wall(doc, h)) for h in hosts]
    t = DB.Transaction(doc, title)
    t.Start()
    try:
        for host, frame in frames:
            engine.remove_bars(doc, host)
            engine.reinforce(doc, host, frame, opts)
        t.Commit()
    except Exception as err:
        if t.HasStarted() and not t.HasEnded():
            t.RollBack()
        dlg.message(u"The bars could not be made, nothing was changed.\n\n{0}".format(err), title=title)
        return False
    return True


def _remove(engine, title, prompt):
    doc, uidoc = revit.doc, revit.uidoc
    hosts = _pick(uidoc, doc, prompt)
    if not hosts:
        return False
    t = DB.Transaction(doc, title + u" - remove")
    t.Start()
    try:
        gone = sum(engine.remove_bars(doc, h) for h in hosts)
        t.Commit()
    except Exception as err:
        if t.HasStarted() and not t.HasEnded():
            t.RollBack()
        dlg.message(u"The bars could not be removed, nothing was changed.\n\n{0}".format(err), title=title)
        return False
    dlg.message(u"Removed {0} bar sets this tool made.".format(gone), title=title)
    return True


def run_action(window, action, engine, title, settings_path):
    """Do what a button asked for (a pick, then the work). Returns True when
    the tool is done and its window should close."""
    save_settings(settings_path, window.settings())
    try:
        if action == "apply":
            return _apply(window, engine, title,
                          u"{0}: select the walls to reinforce, then Finish. ESC goes back.".format(title))
        if action == "remove":
            return _remove(engine, title,
                           u"{0}: select the walls to clear of the bars this tool made, then Finish. "
                           u"ESC goes back.".format(title))
    except OperationCanceledException:
        pass                            # ESC: back to the window
    except ValueError as err:
        dlg.message(unicode(err), title=title)
    return False
