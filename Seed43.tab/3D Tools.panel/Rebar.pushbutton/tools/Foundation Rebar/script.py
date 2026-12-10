# -*- coding: utf-8 -*-
# "Foundation Rebar"
# "Seed43"
# """
# Reinforce concrete pad and strip footings with native Revit rebar from a
# dialogue: pick a layout (pad mat, strip footing, strip with top bars), set
# the bottom and top mats along and across the footing, the covers and the
# hooks, then Apply to the footings you pick. Bars made here are tagged, so
# an update replaces only them and leaves bars drawn by hand.
# """
import io
import os.path as op
import json

import clr
clr.AddReference("PresentationFramework")
clr.AddReference("PresentationCore")
clr.AddReference("WindowsBase")

from System.IO import FileStream, FileMode, FileAccess
from System.Windows import Visibility
from System.Windows.Markup import XamlReader
from System.Windows.Media import SolidColorBrush, Color, DoubleCollection, PenLineCap
from System.Windows.Shapes import Line, Ellipse, Rectangle
from System.Windows.Controls import Canvas

from pyrevit import revit, DB, forms
from Autodesk.Revit.UI.Selection import ObjectType, ISelectionFilter
from Autodesk.Revit.Exceptions import OperationCanceledException
from Autodesk.Revit.DB.Structure import RebarBarType, RebarHookType, RebarHostData

from Snippets import _dialogs as dlg
from Snippets import _userdata
from Snippets import _wall_window as ww
from Snippets._icons import set_header_icon
from Snippets.seed43_theme import apply_seed43_palette, apply_seed43_dimensions

import foundation_engine as engine

doc = revit.doc
uidoc = revit.uidoc

# ── CONSTANTS ───────────────────────────────────────────────────────────────

SCRIPT_DIR = op.dirname(__file__)
TITLE = u"Foundation Rebar"
MM = 304.8
SETTINGS = _userdata.user_path(u"Foundation Rebar", u"settings.json")
STYLES_XAML = op.join(op.dirname(op.abspath(dlg.__file__)), u"Seed43Styles.xaml")
NO_HOOK = u"(no hook)"
BAR_PICK = u"Foundation Rebar: select the footings to reinforce, then Finish. ESC goes back."
BAR_REMOVE = (u"Foundation Rebar: select the footings to clear of the bars this tool made, "
              u"then Finish. ESC goes back.")

# the window's own settings; each layout's defaults (engine.LAYOUTS) go over these
DEFAULTS = {"layout": engine.LAYOUTS[0][0], "size_x": u"1500", "size_y": u"1500", "depth": u"450"}
DEFAULTS.update(engine.LAYOUTS[0][3])

TEXTS = ("size_x", "size_y", "depth", "cover_side", "cover_bottom", "cover_top", "hook_leg",
         "bx_sp", "bx_n", "by_sp", "by_n", "tx_sp", "tx_n", "ty_sp", "ty_n")
MATS = ("bx", "by", "tx", "ty")
BAR_LISTS = tuple((m + "_bar", m + "_bar_cb") for m in MATS)
CHOICES = (("bottom_first", "bottom_first_cb", (u"x", u"y")),
           ("top_first", "top_first_cb", (u"x", u"y")),
           ("bx_mode", "bx_mode_cb", (u"spacing", u"number")),
           ("by_mode", "by_mode_cb", (u"spacing", u"number")),
           ("tx_mode", "tx_mode_cb", (u"spacing", u"number")),
           ("ty_mode", "ty_mode_cb", (u"spacing", u"number")))
SWITCHES = tuple((m + "_on", m + "_on_cb") for m in MATS)
MAT_WORDS = {"bx": u"Bottom, along x", "by": u"Bottom, across", "tx": u"Top, along x",
             "ty": u"Top, across"}

# bars in the drawings: bottom warm, top cool, on concrete grey either theme
INK_BOTTOM = SolidColorBrush(Color.FromRgb(0xD9, 0x5F, 0x1E))
INK_TOP = SolidColorBrush(Color.FromRgb(0x1F, 0x6F, 0xD0))
CONCRETE_BASE = SolidColorBrush(Color.FromRgb(0xC4, 0xC6, 0xC8))
CONCRETE_EDGE = SolidColorBrush(Color.FromRgb(0x3A, 0x40, 0x48))


# ── HELPERS (private to this file) ──────────────────────────────────────────

def _name(element):
    return DB.Element.Name.GetValue(element)


def _load_settings():
    data = {}
    try:
        with io.open(SETTINGS, "r", encoding="utf-8") as f:
            data = json.loads(f.read())
    except Exception:
        pass
    return data


def _save_settings(data):
    try:
        with io.open(SETTINGS, "w", encoding="utf-8") as f:
            f.write(unicode(json.dumps(data, indent=2)))
    except Exception:
        pass


def _full(s):
    """A settings dict with everything filled: the window's defaults, the
    layout's own defaults over them, then `s`."""
    data = dict(DEFAULTS)
    data.update(engine.layout_info(s.get("layout", DEFAULTS["layout"]))[2])
    data.update(s)
    return data


def _line(canvas, brush, x1, y1, x2, y2, thick=1.5, dash=None):
    ln = Line()
    ln.X1, ln.Y1, ln.X2, ln.Y2 = x1, y1, x2, y2
    ln.Stroke = brush
    ln.StrokeThickness = thick
    ln.StrokeStartLineCap = PenLineCap.Round
    ln.StrokeEndLineCap = PenLineCap.Round
    if dash:
        ln.StrokeDashArray = DoubleCollection(dash)
    canvas.Children.Add(ln)


def _rect(canvas, x0, y0, x1, y1):
    r = Rectangle()
    r.Width, r.Height = abs(x1 - x0), abs(y1 - y0)
    r.Fill = CONCRETE_BASE
    r.Stroke = CONCRETE_EDGE
    r.StrokeThickness = 1.5
    Canvas.SetLeft(r, min(x0, x1))
    Canvas.SetTop(r, min(y0, y1))
    canvas.Children.Add(r)


def _dot(canvas, brush, cx, cy, d):
    e = Ellipse()
    e.Width = e.Height = max(d, 3.0)
    e.Fill = brush
    Canvas.SetLeft(e, cx - e.Width / 2.0)
    Canvas.SetTop(e, cy - e.Height / 2.0)
    canvas.Children.Add(e)


def _ink(mat):
    return ww.INK_A if mat["dir"] == u"x" else ww.INK_C


# ── WINDOW ──────────────────────────────────────────────────────────────────

class FoundationWindow(ww.EditMixin, forms.WPFWindow):
    """The Foundation Rebar dialogue. Picks hide it; it comes back after."""

    # Class level, not just set in __init__: the XAML's own Text values fire
    # TextChanged while the window is still loading, before __init__ runs on.
    _ready = False
    _updating = False

    # --- the drawings' input boxes and callouts ---
    STATIC = {}                 # the member sizes are editable on the drawing (only the wall tools show them as words)

    EDITORS = (("size_x", "size_x_tb", "plan_edit"), ("size_y", "size_y_tb", "plan_edit"),
               ("cover_side", "cover_side_tb", "plan_edit"),
               ("depth", "depth_tb", "sec_y_edit"), ("cover_bottom", "cover_bottom_tb", "sec_y_edit"),
               ("cover_top", "cover_top_tb", "sec_y_edit"), ("hook_leg", "hook_leg_tb", "sec_x_edit"))

    CALLOUTS = tuple(
        item
        for m, name in (("bx", u"BOT X"), ("by", u"BOT Y"), ("tx", u"TOP X"), ("ty", u"TOP Y"))
        for item in (
            ("c_%s_sp" % m, "plan_edit", (("bar", m + "_bar_cb"), ("w", u"@"), ("num", m + "_sp_tb"),
                                          ("w", name))),
            ("c_%s_n" % m, "plan_edit", (("num", m + "_n_tb", 32), ("w", u"-"), ("bar", m + "_bar_cb"),
                                         ("w", name)))))

    # --- construction ---
    def __init__(self):
        forms.WPFWindow.__init__(self, op.join(SCRIPT_DIR, "FoundationRebar.xaml"))
        stream = FileStream(STYLES_XAML, FileMode.Open, FileAccess.Read)
        try:
            self.Resources.MergedDictionaries.Add(XamlReader.Load(stream))
        finally:
            stream.Close()
        apply_seed43_palette(self, SCRIPT_DIR)
        apply_seed43_dimensions(self, SCRIPT_DIR)
        set_header_icon(self, SCRIPT_DIR)

        self.action = None
        self._build_editors()
        self.PreviewMouseDown += self._click_off
        self._bar_types = sorted(DB.FilteredElementCollector(doc).OfClass(RebarBarType),
                                 key=lambda b: (b.BarNominalDiameter, _name(b)))
        self._hook_types = sorted(DB.FilteredElementCollector(doc).OfClass(RebarHookType),
                                  key=_name)
        self._layouts = engine.layout_names()
        for _k, n in self._layouts:
            self.layout_cb.Items.Add(n)
        for _key, combo in BAR_LISTS:
            for b in self._bar_types:
                getattr(self, combo).Items.Add(_name(b))
        self.hook_cb.Items.Add(NO_HOOK)
        for h in self._hook_types:
            self.hook_cb.Items.Add(_name(h))
        self._apply_settings(_load_settings())

    # --- filling the form ---
    def _apply_settings(self, s):
        """Put a settings dict (as settings() makes) into the form. Anything
        missing takes the layout's default."""
        s = _full(s)
        self._ready = False
        try:
            keys = [k for k, _n in self._layouts]
            self.layout_cb.SelectedIndex = keys.index(s["layout"]) if s["layout"] in keys else 0
            for key in TEXTS:
                getattr(self, key + "_tb").Text = unicode(s.get(key, u""))
            for key, combo in BAR_LISTS:
                cb = getattr(self, combo)
                names = [unicode(i) for i in cb.Items]
                cb.SelectedIndex = names.index(s[key]) if s.get(key) in names else (0 if names else -1)
            names = [unicode(i) for i in self.hook_cb.Items]
            self.hook_cb.SelectedIndex = names.index(s.get("hook")) if s.get("hook") in names else 0
            for key, combo, values in CHOICES:
                getattr(self, combo).SelectedIndex = (values.index(s[key]) if s.get(key) in values else 0)
            for key, box in SWITCHES:
                getattr(self, box).IsChecked = bool(s.get(key))
            if not self._bar_types:
                self.apply_btn.IsEnabled = False
        finally:
            self._ready = True
        self._show_modes()
        self._update()

    def settings(self):
        """Everything in the form, as strings and flags (what is saved)."""
        s = {"layout": self.layout_key(), "hook": unicode(self.hook_cb.SelectedItem or NO_HOOK)}
        for key in TEXTS:
            s[key] = getattr(self, key + "_tb").Text or u""
        for key, combo in BAR_LISTS:
            s[key] = unicode(getattr(self, combo).SelectedItem or u"")
        for key, combo, values in CHOICES:
            i = getattr(self, combo).SelectedIndex
            s[key] = values[i] if 0 <= i < len(values) else values[0]
        for key, box in SWITCHES:
            s[key] = bool(getattr(self, box).IsChecked)
        return s

    def layout_key(self):
        i = self.layout_cb.SelectedIndex
        return self._layouts[i][0] if 0 <= i < len(self._layouts) else self._layouts[0][0]

    def layout_changed(self, sender, args):
        """A new layout: its standard bars, keeping the covers and size typed."""
        if not self._ready:
            return
        keep = dict((k, v) for k, v in self.settings().items()
                    if k in ("size_x", "size_y", "depth", "cover_side", "cover_bottom", "cover_top"))
        keep["layout"] = self.layout_key()
        _n, kind, _d = engine.layout_info(keep["layout"])
        if kind == u"strip":
            if keep.get("size_x") == u"1500":
                keep.update({"size_x": u"4000", "size_y": u"600", "depth": u"400"})
        elif keep.get("size_x") == u"4000":
            keep.update({"size_x": u"1500", "size_y": u"1500", "depth": u"450"})
        self._apply_settings(keep)

    def reset_clicked(self, sender, args):
        self._apply_settings({"layout": self.layout_key()})

    def _show_modes(self):
        """Each mat shows the box for its spread: a spacing or a number."""
        for m in MATS:
            number = getattr(self, m + "_mode_cb").SelectedIndex == 1
            getattr(self, m + "_sp_tb").Visibility = Visibility.Collapsed if number else Visibility.Visible
            getattr(self, m + "_sp_unit").Visibility = Visibility.Collapsed if number else Visibility.Visible
            getattr(self, m + "_n_tb").Visibility = Visibility.Visible if number else Visibility.Collapsed

    # --- reading the form ---
    def _num(self, box, label):
        try:
            return float((box.Text or u"").strip())
        except ValueError:
            raise ValueError(u"{0} is not a number.".format(label))

    def _pick(self, combo, items, offset=0):
        i = combo.SelectedIndex - offset
        return items[i] if 0 <= i < len(items) else None

    def options(self):
        """The form as engine options (mm, Revit types). Raises ValueError."""
        if not self._bar_types:
            raise ValueError(u"No rebar bar types here. Rebar tools need a project (not a family) with bar types: use Rebar Settings, Load NZ Rebar Sizes.")
        n = self._num
        o = {"layout": self.layout_key(),
             "cover_side": n(self.cover_side_tb, u"Side cover"),
             "cover_bottom": n(self.cover_bottom_tb, u"Bottom cover"),
             "cover_top": n(self.cover_top_tb, u"Top cover"),
             "hook_type": self._pick(self.hook_cb, self._hook_types, 1),
             "hook_leg": n(self.hook_leg_tb, u"Hook leg")}
        for key, combo, values in CHOICES:
            i = getattr(self, combo).SelectedIndex
            o[key] = values[i] if 0 <= i < len(values) else values[0]
        any_on = False
        for m in MATS:
            o[m + "_on"] = bool(getattr(self, m + "_on_cb").IsChecked)
            o[m + "_bar"] = self._pick(getattr(self, m + "_bar_cb"), self._bar_types)
            if o[m + "_on"]:
                any_on = True
                label = MAT_WORDS[m]
                if o[m + "_bar"] is None:
                    raise ValueError(u"Choose a bar for {0}.".format(label.lower()))
                o[m + "_sp"] = n(getattr(self, m + "_sp_tb"), label + u" spacing")
                o[m + "_n"] = n(getattr(self, m + "_n_tb"), label + u" number")
                if o[m + "_mode"] == u"spacing" and o[m + "_sp"] <= 0:
                    raise ValueError(u"{0}: the spacing must be above 0.".format(label))
                if o[m + "_mode"] == u"number" and o[m + "_n"] < 1:
                    raise ValueError(u"{0}: at least 1 bar.".format(label))
            else:
                o[m + "_sp"], o[m + "_n"] = 100.0, 1
        if not any_on:
            raise ValueError(u"Switch on at least one mat of bars.")
        if min(o["cover_side"], o["cover_bottom"], o["cover_top"]) < 0:
            raise ValueError(u"The cover cannot be below 0.")
        return o

    def preview(self):
        """(options, numbers, plan) for the drawings and the calculations,
        with the footing size typed in the panel. Raises ValueError."""
        opts = self.options()
        o = engine.numbers(opts)
        o["X"] = self._num(self.size_x_tb, u"Length")
        o["Y"] = self._num(self.size_y_tb, u"Width")
        o["D"] = self._num(self.depth_tb, u"Depth")
        if min(o["X"], o["Y"], o["D"]) <= 0:
            raise ValueError(u"The footing's size must be above 0.")
        plan = engine.layout(o)
        for m in plan["mats"]:
            if m["edge"] <= 0 or m["b"] <= m["a"]:
                raise ValueError(u"The bars do not fit inside the cover.")
        for face, cov in ((u"b", o["cover_bottom"]), (u"t", o["cover_top"])):
            used = cov + sum(m["dm"] for m in plan["mats"] if m["face"] == face)
            if used > o["D"]:
                raise ValueError(u"The {0} bars do not fit in the depth.".format(
                    u"bottom" if face == u"b" else u"top"))
        return opts, o, plan

    # --- refreshing ---
    def inputs_changed(self, sender, args):
        self._show_modes()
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
        canvases = (self.plan_canvas, self.sec_y_canvas, self.sec_x_canvas)
        try:
            opts, o, plan = self.preview()
        except ValueError as err:
            self.status_tb.Text = unicode(err)
            self.note_tb.Text = unicode(err)
            self.apply_btn.IsEnabled = False
            for canvas in canvases:
                canvas.Children.Clear()
            self.hide_editors()
            for m in MATS:
                getattr(self, "calc_{0}_tb".format(m)).Text = u""
            self.calc_steel_tb.Text = self.calc_rate_tb.Text = u""
            return
        self.status_tb.Text = u""
        self.note_tb.Text = u""
        self.apply_btn.IsEnabled = bool(self._bar_types)
        self.begin_draw()
        self._draw_plan(o, plan)
        self._draw_section(self.sec_y_canvas, o, plan, u"y")
        self._draw_section(self.sec_x_canvas, o, plan, u"x")
        self.end_draw()
        self._calc(o, plan)

    def _calc(self, o, plan):
        lengths = engine.bar_length(plan, o)
        steel = 0.0
        for m in MATS:
            tb = getattr(self, "calc_{0}_tb".format(m))
            mat = [x for x in plan["mats"] if x["id"] == m]
            if not mat:
                tb.Text = u"-"
                continue
            mat = mat[0]
            kg = lengths[m] * 0.00617 * o[m + "_d"] ** 2
            steel += kg
            tb.Text = u"{0} x {1}  {2:.0f} kg".format(len(mat["pos"]), _name(o[m + "_bar"]), kg)
        vol = plan["X"] * plan["Y"] * plan["D"] / 1e9
        self.calc_steel_tb.Text = u"{0:.0f} kg".format(steel)
        self.calc_rate_tb.Text = u"{0:.0f} kg/m3".format(steel / vol) if vol > 0 else u""

    # --- drawings ---
    def _draw_plan(self, o, plan):
        canvas = self.plan_canvas
        canvas.Children.Clear()
        ink = self.TryFindResource("BrushTextPrimary")
        h = 620.0
        X, Y = plan["X"], plan["Y"]
        k = min(340.0 / X, (h - 150.0) / Y)
        cx, cy = 210.0, h / 2.0 - 10.0

        def sx(x):
            return cx + x * k

        def sy(y):
            return cy - y * k
        xa, xb, yt, yb = sx(-X / 2.0), sx(X / 2.0), sy(Y / 2.0), sy(-Y / 2.0)
        _rect(canvas, xa, yt, xb, yb)
        # top mats last, dashed, so the bottom mat shows through them
        for mat in sorted(plan["mats"], key=lambda m: m["face"] == u"t"):
            dash = [4.0, 3.0] if mat["face"] == u"t" else None
            thick = max(2.4, min(mat["dm"] * k, 3.4))
            for p in mat["pos"]:
                if mat["dir"] == u"x":
                    ww.bar_line(canvas, _ink(mat), sx(mat["a"]), sy(p), sx(mat["b"]), sy(p), thick)
                else:
                    ww.bar_line(canvas, _ink(mat), sx(p), sy(mat["a"]), sx(p), sy(mat["b"]), thick)

        # --- dimensions: the length under it, the width on the left, the side cover ---
        yd = yt - 56.0
        for x in (xa, xb):
            ww.ext_line(canvas, ink, x, yt - 4.0, x, yd - 6.0)
        ww.dim_line(canvas, ink, xa, yd, xb, yd)
        self.place_editor("size_x", (xa + xb) / 2.0, yd)
        xd = xa - 56.0
        for y in (yt, yb):
            ww.ext_line(canvas, ink, xa - 4.0, y, xd - 6.0, y)
        ww.dim_line(canvas, ink, xd, yt, xd, yb)
        self.place_editor("size_y", xd, (yt + yb) / 2.0, -90.0)
        yc = yt - 22.0
        ww.ext_line(canvas, ink, xa, yt - 3.0, xa, yc - 6.0)
        ww.ext_line(canvas, ink, xa + o["cover_side"] * k, yt - 3.0, xa + o["cover_side"] * k, yc - 6.0)
        ww.dim_outside(canvas, ink, xa, yc, xa + max(o["cover_side"] * k, 3.0), yc)
        self.place_editor("cover_side", xa + 34.0, yc - 16.0)

        # --- callouts: each mat, its bar and spacing or number ---
        picks = []
        for mat in plan["mats"]:
            mid = (mat["a"] + mat["b"]) / 2.0
            p = mat["pos"][len(mat["pos"]) // 2]
            if mat["dir"] == u"x":
                ax, ay = sx(mat["b"]) - 6.0, sy(p)
            else:
                ax, ay = sx(max(mat["pos"])), sy(mid)
            key = "c_%s_%s" % (mat["id"], "n" if mat["mode"] == u"number" else "sp")
            picks.append((key, ax, ay))
        self.callout_elbows(canvas, [(k, a, b, False) for k, a, b in picks], 396.0, 130.0, 64.0, 2.0, 0.0)

    def _draw_section(self, canvas, o, plan, horiz):
        """A section looking along the other direction: the bars running in
        `horiz` as lines (with their hooks), the ones across as dots."""
        canvas.Children.Clear()
        ink = self.TryFindResource("BrushTextPrimary")
        w, h = 400.0, 230.0
        span = plan["Y"] if horiz == u"y" else plan["X"]
        D = plan["D"]
        k = min((w - 130.0) / span, (h - 90.0) / D)
        cx, cy = 150.0, h / 2.0 - 8.0

        def sx(x):
            return cx + x * k

        def sz(z):
            return cy + (D / 2.0 - z) * k
        xl, xr = sx(-span / 2.0), sx(span / 2.0)
        _rect(canvas, xl, sz(D), xr, sz(0))
        for mat in plan["mats"]:
            z = mat["z"]
            if mat["dir"] == horiz:
                leg = (o["hook_leg"] or 12 * mat["dm"]) if mat["hook"] else 0.0
                turn = 1 if mat["hook"] == u"up" else -1
                a, b = mat["a"], mat["b"]
                thick = max(2.4, min(mat["dm"] * k, 3.6))
                ww.bar_line(canvas, _ink(mat), sx(a), sz(z), sx(b), sz(z), thick)
                if mat["hook"]:
                    ww.bar_line(canvas, _ink(mat), sx(a), sz(z), sx(a), sz(z + turn * leg), thick)
                    ww.bar_line(canvas, _ink(mat), sx(b), sz(z), sx(b), sz(z + turn * leg), thick)
            else:
                for p in mat["pos"]:
                    _dot(canvas, _ink(mat), sx(p), sz(z), mat["dm"] * k)

        # --- dimensions: the depth on the right, the covers, the hook's leg ---
        if horiz == u"y":
            xd = xr + 30.0
            for z in (0.0, D):
                ww.ext_line(canvas, ink, xr + 4.0, sz(z), xd + 6.0, sz(z))
            ww.dim_line(canvas, ink, xd, sz(D), xd, sz(0))
            self.place_editor("depth", xd, (sz(D) + sz(0)) / 2.0, -90.0)
            xm = (xl + xr) / 2.0 + 20.0
            ww.dim_outside(canvas, ink, xm, sz(0), xm, sz(o["cover_bottom"]))
            self.place_editor("cover_bottom", xm + 30.0, sz(0) + 14.0)
            ww.dim_outside(canvas, ink, xm, sz(D), xm, sz(D - o["cover_top"]))
            self.place_editor("cover_top", xm + 30.0, sz(D) - 14.0)
        else:
            hooked = [m for m in plan["mats"] if m["dir"] == horiz and m["hook"]]
            if hooked:
                m = hooked[0]
                leg = (o["hook_leg"] or 12 * m["dm"])
                turn = 1 if m["hook"] == u"up" else -1
                xh = sx(m["a"]) - 22.0
                ww.dim_outside(canvas, ink, xh, sz(m["z"]), xh, sz(m["z"] + turn * leg))
                self.place_editor("hook_leg", xh - 26.0, sz(m["z"] + turn * leg / 2.0))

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

class _FootingFilter(ISelectionFilter):
    """Pad and strip footings that can host rebar."""

    def AllowElement(self, element):
        if element.Category is None or engine.eid(element.Category.Id) != int(
                DB.BuiltInCategory.OST_StructuralFoundation):
            return False
        if not isinstance(element, (DB.FamilyInstance, DB.WallFoundation)):
            return False
        data = RebarHostData.GetRebarHostData(element)
        return data is not None and data.IsValidHost()

    def AllowReference(self, reference, position):
        return False


def _pick(prompt):
    with forms.WarningBar(title=prompt):
        refs = uidoc.Selection.PickObjects(ObjectType.Element, _FootingFilter(), prompt)
    return [doc.GetElement(r) for r in refs]


def _apply(window):
    """Pick footings and reinforce each at its own size, replacing the bars
    this tool made before. One undo. Returns True when done."""
    opts = window.options()
    hosts = _pick(BAR_PICK)
    if not hosts:
        return False
    frames = [(h, engine.from_host(doc, h)[0]) for h in hosts]
    t = DB.Transaction(doc, u"Foundation Rebar")
    t.Start()
    try:
        for host, frame in frames:
            engine.remove_bars(doc, host)
            engine.reinforce(doc, host, frame, opts)
        t.Commit()
    except Exception as err:
        if t.HasStarted() and not t.HasEnded():
            t.RollBack()
        dlg.message(u"The bars could not be made, nothing was changed.\n\n{0}".format(err), title=TITLE)
        return False
    return True


def _remove(window):
    """Pick footings and delete the bars this tool made in them. One undo."""
    hosts = _pick(BAR_REMOVE)
    if not hosts:
        return False
    t = DB.Transaction(doc, u"Foundation Rebar - remove")
    t.Start()
    try:
        gone = sum(engine.remove_bars(doc, h) for h in hosts)
        t.Commit()
    except Exception as err:
        if t.HasStarted() and not t.HasEnded():
            t.RollBack()
        dlg.message(u"The bars could not be removed, nothing was changed.\n\n{0}".format(err), title=TITLE)
        return False
    dlg.message(u"Removed {0} bar sets this tool made.".format(gone), title=TITLE)
    return True


def run_action(window, action):
    """Do what a button asked for (a pick, then the work). Returns True when
    the tool is done and its window should close. Used by this tool's own
    main() and by the Rebar window, which hosts the tool."""
    _save_settings(window.settings())
    try:
        if action == "apply":
            if _apply(window):
                return True
        elif action == "remove":
            if _remove(window):
                return True
    except OperationCanceledException:
        pass                            # ESC: back to the window
    except ValueError as err:
        dlg.message(unicode(err), title=TITLE)
    return False


def main():
    window = FoundationWindow()
    while True:
        window.action = None
        window.ShowDialog()
        action = window.action
        if action is None:
            break
        if run_action(window, action):
            break
    _save_settings(window.settings())


if __name__ == "__main__":
    main()
