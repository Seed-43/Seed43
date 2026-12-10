# -*- coding: utf-8 -*-
# "Rebar"
# "Seed43"
# """
# One window for the reinforcement of every host (pad, column, wall, beam, slab)
# and the settings shared by all of them. The fields, the defaults and the
# calculations live in lib/Snippets/_rebar_spec.py, the drawings in
# _rebar_draw.py; this file only builds the window from them and saves the
# values as JSON.
# """
import copy
import io
import json
import os.path as op

import clr
clr.AddReference("System")
clr.AddReference("PresentationFramework")
clr.AddReference("PresentationCore")
clr.AddReference("WindowsBase")

from System import Double
from System.IO import FileStream, FileMode, FileAccess
from System.Windows import (Thickness, HorizontalAlignment, VerticalAlignment, GridLength, GridUnitType,
                            TextAlignment, Size, Visibility, CornerRadius, FontWeights)
from System.Windows.Controls import (Grid, ColumnDefinition, StackPanel, TextBox, TextBlock, CheckBox, ComboBox,
                                     Button, Border, Canvas, Orientation, Viewbox, WrapPanel, Control, RowDefinition)
from System.Windows.Controls.Primitives import UniformGrid
from System.Windows.Input import Cursors
from System.Windows.Media import Brushes
from System.Windows.Markup import XamlReader
from System.Windows.Media import (SolidColorBrush, Color, DoubleCollection, RotateTransform, PointCollection,
                                  Stretch, ScaleTransform, TranslateTransform, TransformGroup)
from System.Windows.Media import ColorConverter
from System.Windows.Shapes import Line, Rectangle, Ellipse, Polyline, Polygon
from System.Windows import Point

from pyrevit import forms

from Snippets import _dialogs as dlg
from Snippets import _userdata
from Snippets import _rebar_spec as sp
from Snippets import _rebar_draw as dr
from Snippets._icons import set_header_icon
from Snippets.seed43_theme import apply_seed43_palette, apply_seed43_dimensions

# ── CONSTANTS ───────────────────────────────────────────────────────────────

SCRIPT_DIR = op.dirname(__file__)
import sys
if SCRIPT_DIR not in sys.path:
    sys.path.insert(0, SCRIPT_DIR)
TITLE = u"Rebar"
SETTINGS = _userdata.user_path(u"New Rebar", u"settings.json")
PAYLOAD = _userdata.user_path(u"New Rebar", u"last_payload.json")
TEMPLATES = _userdata.user_path(u"New Rebar", u"templates")
STYLES_XAML = op.join(op.dirname(op.abspath(dlg.__file__)), u"Seed43Styles.xaml")

# bar colours the swatch button cycles through
SWATCHES = [u"#c0392b", u"#378ADD", u"#D85A30", u"#1D9E75", u"#E0A030", u"#9b59b6", u"#e8e8e8"]
HOST_NAMES = sp.HOST_LABEL


# ── HELPERS (private to this file) ──────────────────────────────────────────

def _brush(hexs):
    c = ColorConverter.ConvertFromString(hexs)
    return SolidColorBrush(c)


def _num(text):
    """A number typed in a box (comma allowed); None when it is not one."""
    try:
        x = float(unicode(text).replace(u",", u"."))
    except ValueError:
        return None
    return x if abs(x) < 1e9 else None


def _as_number(x, f):
    """A float as an int when the field is whole numbers or the value is whole."""
    if f.get("int") or x == int(x):
        return int(x)
    return x


def _read_json(path):
    try:
        with io.open(path, "r", encoding="utf-8") as fh:
            return json.loads(fh.read())
    except Exception:
        return None


def _write_json(path, data):
    with io.open(path, "w", encoding="utf-8") as fh:
        fh.write(unicode(json.dumps(data, indent=2, ensure_ascii=False)))


def _save_settings(data):
    """Used by the Rebar43 shell on exit: `data` is the window's state."""
    try:
        _write_json(SETTINGS, data)
    except Exception:
        pass


# ── WINDOW ──────────────────────────────────────────────────────────────────

ZOOM_MIN, ZOOM_MAX = 1.0, 8.0          # whole drawing .. 8 times in


class NewRebarWindow(forms.WPFWindow):
    """The reinforcement dialogue for every host."""

    _ready = False

    # --- construction ---
    def __init__(self):
        forms.WPFWindow.__init__(self, op.join(SCRIPT_DIR, "NewRebar.xaml"))
        stream = FileStream(STYLES_XAML, FileMode.Open, FileAccess.Read)
        try:
            self.Resources.MergedDictionaries.Add(XamlReader.Load(stream))
        finally:
            stream.Close()
        apply_seed43_palette(self, SCRIPT_DIR)
        apply_seed43_dimensions(self, SCRIPT_DIR)
        set_header_icon(self, SCRIPT_DIR)

        self.action = None
        self.st = sp.all_defaults()
        saved = _read_json(SETTINGS)
        if saved:
            sp.merge_settings(self.st, saved)
        self._load_levels()
        self._load_marks()
        self.host = u"Pad"
        self._tpl = {}                  # host -> name of the template last loaded or saved
        self.sel = {}
        for h in sp.HOSTS:
            self.sel[h] = sp.SPEC[h]["tree"][0][1]
        self.view = {}
        self._rows = {}                 # field key -> (row, control, field) for the shown section
        self._banner = None
        self._ready = True
        self._build_hosts()
        self._show_host()

    def _load_levels(self):
        """The model's levels (lowest first) for the Stair / Level list."""
        try:
            from pyrevit import revit, DB
            lv = sorted(DB.FilteredElementCollector(revit.doc).OfClass(DB.Level), key=lambda l: l.Elevation)
            names = [DB.Element.Name.GetValue(l) for l in lv]
        except Exception:
            names = []
        if names:
            sp.STAIR_LEVELS[:] = names
        geo = self.st["Stair"]["geo"]
        if geo["level"] not in sp.STAIR_LEVELS:
            geo["level"] = sp.STAIR_LEVELS[0]

    def _load_marks(self):
        """The Mark and Type Mark values in the model for the Apply to list."""
        try:
            import revit_apply
            from pyrevit import revit
            marks = revit_apply.list_marks(revit.doc)
        except Exception:
            marks = []
        sp.MARK_OPTS[:] = marks or [u"(no marks in the model)"]
        for h in sp.HOSTS:
            g = self.st[h].get("geo", {})
            if "tmark" in g and g["tmark"] not in sp.MARK_OPTS:
                g["tmark"] = sp.MARK_OPTS[0]

    # --- state ---
    def settings(self):
        """The whole state (what is saved)."""
        return self.st

    def _geo(self):
        return self.st[self.host].get("geo", {})

    def _sec(self):
        return self.sel[self.host]

    def _values(self):
        return self.st[self.host][self._sec()]

    def _fields(self):
        return sp.SPEC[self.host]["sec"][self._sec()]

    def _status(self, text, bad=False):
        self.status_tb.Text = text
        self.status_tb.SetResourceReference(TextBlock.ForegroundProperty,
                                            "BrushDanger" if bad else "BrushTextMuted")


    # --- hosts, tree, form ---
    def _item(self, text, handler, pad, radius=6.0):
        """A plain text item (host, tree row, drawing tab) that can be marked."""
        b = Border()
        b.Padding = pad
        b.CornerRadius = CornerRadius(radius)
        b.BorderThickness = Thickness(1)
        b.Cursor = Cursors.Hand
        b.Background = Brushes.Transparent
        b.BorderBrush = Brushes.Transparent
        t = TextBlock()
        t.Text = text
        b.Child = t
        b.MouseLeftButtonDown += handler
        return b

    def _build_hosts(self):
        self._host_btns = {}
        for h in sp.HOSTS:
            b = self._item(HOST_NAMES.get(h, h), self._host_handler(h), Thickness(16, 5, 16, 5))
            b.Margin = Thickness(0, 0, 4, 0)
            self.host_bar.Children.Add(b)
            self._host_btns[h] = b

    def _host_handler(self, h):
        def click(sender, args):
            self.host = h
            self._show_host()
        return click

    def _mark(self, item, on, border=True, underline=False):
        """Selected: accent text on the selected row colour (and an accent outline)."""
        t = item.Child
        if on:
            item.SetResourceReference(Border.BackgroundProperty, "BrushSelectedRowBg")
            t.SetResourceReference(TextBlock.ForegroundProperty, "BrushPrimaryGreen")
            if border:
                item.SetResourceReference(Border.BorderBrushProperty, "BrushPrimaryGreen")
        else:
            item.Background = Brushes.Transparent
            item.BorderBrush = Brushes.Transparent
            if underline:
                t.SetResourceReference(TextBlock.ForegroundProperty, "BrushTextMuted")
            else:
                t.SetResourceReference(TextBlock.ForegroundProperty, "BrushTextPrimary")

    def _show_host(self):
        for h, b in self._host_btns.items():
            self._mark(b, h == self.host)
            if h != self.host:
                b.Child.SetResourceReference(TextBlock.ForegroundProperty, "BrushTextMuted")
        self.header_subtitle_tb.Text = u"| " + HOST_NAMES.get(self.host, self.host)
        self._sync_action_buttons()
        self._build_tree()
        self._build_form()

    def _sync_action_buttons(self):
        """Stair has two actions, Create and Update selected; the other hosts
        keep the one Apply."""
        stair = self.host == u"Stair"
        self.apply_btn.Content = u"Create" if stair else u"Apply"
        self.update_btn.Visibility = Visibility.Visible if stair else Visibility.Collapsed

    def _build_tree(self):
        self.tree_panel.Children.Clear()
        self._tree_btns = {}
        for label, key in sp.SPEC[self.host]["tree"]:
            b = self._item(label, self._tree_handler(key), Thickness(20, 4, 8, 4), 4.0)
            self.tree_panel.Children.Add(b)
            self._tree_btns[key] = b
            self._mark(b, key == self._sec(), False)

    def _tree_handler(self, key):
        def click(sender, args):
            self.sel[self.host] = key
            for k, b in self._tree_btns.items():
                self._mark(b, k == key, False)
            self._build_form()
        return click

    def _build_form(self):
        self._ready = False
        self.form_panel.Children.Clear()
        self._rows = {}
        self._banner = None
        title = TextBlock()
        name = u""
        for label, key in sp.SPEC[self.host]["tree"]:
            if key == self._sec():
                name = label
        title.Text = u"%s: %s" % (HOST_NAMES.get(self.host, self.host), name)
        title.FontWeight = FontWeights.SemiBold
        title.FontSize = 13
        title.Margin = Thickness(0, 0, 0, 6)
        title.SetResourceReference(TextBlock.ForegroundProperty, "BrushTextPrimary")
        self.form_panel.Children.Add(title)
        v, g = self._values(), self._geo()
        if self.host != u"All" and self._sec() == sp.SPEC[self.host]["tree"][0][1]:
            self.form_panel.Children.Add(self._template_bar())
        for f in self._fields():
            if f.get("g"):
                self.form_panel.Children.Add(self._group(f["g"]))
                if f.get("btn"):
                    b = Button()
                    b.Content = f["btn"]
                    b.Style = self.FindResource("SecondaryButtonStyle")
                    b.HorizontalAlignment = HorizontalAlignment.Left
                    b.Margin = Thickness(0, 0, 0, 6)
                    b.Click += {"pick": self.pick_clicked, "stair_import": self.stair_import_clicked}.get(
                        f.get("act"), self.detect_clicked)
                    self.form_panel.Children.Add(b)
            elif f["t"] == "h":
                continue
            elif f["t"] == "tbl":
                self._add_table(f, v)
            elif f["k"] == "state":
                self._add_banner()
            else:
                self._add_row(f, v, g)
        self._ready = True
        self._refresh()

    # --- user templates (one host's settings, by name) ---
    def _tpl_dir(self):
        return op.join(TEMPLATES, self.host)

    def _tpl_names(self):
        import os
        d = self._tpl_dir()
        if not op.isdir(d):
            return []
        return sorted(op.splitext(n)[0] for n in os.listdir(d) if n.lower().endswith(u".json"))

    def _tpl_prefix(self):
        return HOST_NAMES.get(self.host, self.host)

    def _template_bar(self):
        row = Grid()
        row.Margin = Thickness(0, 0, 0, 8)
        for w, star in ((1.0, True), (64.0, False), (64.0, False)):
            cd = ColumnDefinition()
            cd.Width = GridLength(w, GridUnitType.Star if star else GridUnitType.Pixel)
            row.ColumnDefinitions.Add(cd)
        combo = ComboBox()
        combo.Style = self.FindResource("ComboBoxStyle")
        none = u"(Template: choose a saved layout)"
        combo.Items.Add(none)
        for n in self._tpl_names():
            combo.Items.Add(n)
        cur = self._tpl.get(self.host)
        combo.SelectedItem = cur if cur in self._tpl_names() else none
        combo.SelectionChanged += self._tpl_chosen
        Grid.SetColumn(combo, 0)
        row.Children.Add(combo)
        for i, (text, fn) in enumerate(((u"Save", self._tpl_save), (u"Delete", self._tpl_delete))):
            b = Button()
            b.Content = text
            b.Margin = Thickness(6, 0, 0, 0)
            b.Style = self.FindResource("SecondaryButtonStyle")
            b.Click += fn
            Grid.SetColumn(b, i + 1)
            row.Children.Add(b)
        return row

    def _tpl_chosen(self, sender, args):
        if not self._ready or sender.SelectedItem is None or sender.SelectedIndex < 1:
            return
        name = unicode(sender.SelectedItem)
        data = _read_json(op.join(self._tpl_dir(), name + u".json"))
        if not isinstance(data, dict):
            self._status(u"Could not read template %s" % name, True)
            return
        sp.merge_settings(self.st, {"hosts": {self.host: data}})
        self._tpl[self.host] = name
        self._build_form()
        self._status(u"Loaded %s" % name)

    def _tpl_save(self, sender, args):
        names = self._tpl_names()
        n = 1
        while u"%s %02d" % (self._tpl_prefix(), n) in names:
            n += 1
        name = forms.ask_for_string(default=self._tpl.get(self.host) or u"%s %02d" % (self._tpl_prefix(), n),
                                    prompt=u"Name this layout:", title=u"Save template")
        if not name:
            return
        name = u"".join(c for c in name.strip() if c not in u'/:*?"<>|' + chr(92)) or u"Template"
        if name in names and not forms.alert(u"Replace the template \"%s\"?" % name, yes=True, no=True):
            return
        import os
        if not op.isdir(self._tpl_dir()):
            os.makedirs(self._tpl_dir())
        data = copy.deepcopy(self.st[self.host])
        if "shape" in data.get("geo", {}):
            data["geo"]["shape"] = None                    # a template holds bars, not one element's outline
        _write_json(op.join(self._tpl_dir(), name + u".json"), data)
        self._tpl[self.host] = name
        self._build_form()
        self._status(u"Saved %s" % name)

    def _tpl_delete(self, sender, args):
        name = self._tpl.get(self.host)
        if not name or name not in self._tpl_names():
            self._status(u"Choose a template to delete first", True)
            return
        if not forms.alert(u"Delete the template \"%s\"?" % name, yes=True, no=True):
            return
        import os
        os.remove(op.join(self._tpl_dir(), name + u".json"))
        self._tpl.pop(self.host, None)
        self._build_form()
        self._status(u"Deleted %s" % name)

    def _group(self, text):
        b = Border()
        b.BorderThickness = Thickness(0, 1, 0, 0)
        b.Margin = Thickness(0, 12, 0, 6)
        b.Padding = Thickness(0, 8, 0, 0)
        b.SetResourceReference(Border.BorderBrushProperty, "BrushBorderMuted")
        t = TextBlock()
        t.Text = text
        t.FontWeight = FontWeights.SemiBold
        t.SetResourceReference(TextBlock.ForegroundProperty, "BrushTextPrimary")
        b.Child = t
        return b

    def _add_banner(self):
        b = Border()
        b.CornerRadius = CornerRadius(4)
        b.Padding = Thickness(6)
        b.Margin = Thickness(0, 6, 0, 6)
        t = TextBlock()
        t.HorizontalAlignment = HorizontalAlignment.Center
        b.Child = t
        self.form_panel.Children.Add(b)
        self._banner = (b, t)

    def _add_row(self, f, v, g):
        row = Grid()
        row.Margin = Thickness(0, 3, 0, 3)
        for w in (1.0, 112.0, 34.0):
            cd = ColumnDefinition()
            cd.Width = GridLength(w, GridUnitType.Star if w == 1.0 else GridUnitType.Pixel)
            row.ColumnDefinitions.Add(cd)
        lab = TextBlock()
        lab.Text = f["l"]
        lab.VerticalAlignment = VerticalAlignment.Center
        lab.TextTrimming = System_TextTrimming_Ellipsis()
        lab.SetResourceReference(TextBlock.ForegroundProperty, "BrushTextMuted")
        Grid.SetColumn(lab, 0)
        row.Children.Add(lab)
        ctl = self._make_control(f, v)
        Grid.SetColumn(ctl, 1)
        row.Children.Add(ctl)
        if f.get("u"):
            u = TextBlock()
            u.Text = f["u"]
            u.Margin = Thickness(8, 0, 0, 0)
            u.FontSize = 11
            u.VerticalAlignment = VerticalAlignment.Center
            u.Opacity = 0.55
            u.SetResourceReference(TextBlock.ForegroundProperty, "BrushTextPrimary")
            Grid.SetColumn(u, 2)
            row.Children.Add(u)
        self.form_panel.Children.Add(row)
        self._rows[f["k"]] = (row, ctl, f)

    def _make_control(self, f, v):
        t = f["t"]
        if t in ("n", "t"):
            c = TextBox()
            c.Style = self.FindResource("TextBoxStyle")
            c.Text = unicode(v[f["k"]])
            c.TextChanged += self._text_handler(f)
            return c
        if t == "o":
            c = TextBox()
            c.Style = self.FindResource("TextBoxStyle")
            c.IsReadOnly = True
            c.Opacity = 0.8
            return c
        if t == "s":
            c = ComboBox()
            c.Style = self.FindResource("ComboBoxStyle")
            for o in f["o"]:
                c.Items.Add(o)
            cur = v[f["k"]]
            c.SelectedIndex = f["o"].index(cur) if cur in f["o"] else 0
            c.SelectionChanged += self._combo_handler(f)
            return c
        if t == "k":
            c = CheckBox()
            c.Style = self.FindResource("CheckBoxStyle")
            c.IsChecked = bool(v[f["k"]])
            c.HorizontalAlignment = HorizontalAlignment.Left
            c.Checked += self._check_handler(f)
            c.Unchecked += self._check_handler(f)
            return c
        c = Button()                    # colour: a swatch that cycles
        c.Height = 24
        c.Background = _brush(v[f["k"]])
        c.Click += self._swatch_handler(f)
        return c

    # --- field handlers ---
    def _set(self, f, value):
        self._values()[f["k"]] = value
        if self.host == u"All":
            if f["k"] == "exp":
                sp.apply_exposure(self.st)
                self._build_form()
                return
            sp.sync_covers(self.st)
        if self.host in (u"Pad", u"Column"):
            sp.sync_lap(self.st)
        self._refresh()

    def _text_handler(self, f):
        def changed(sender, args):
            if not self._ready:
                return
            if f["t"] == "t":
                self._set(f, sender.Text)
                return
            x = _num(sender.Text)
            if x is None:
                self._values()[f["k"]] = float("nan")
                self._refresh()
                return
            self._set(f, _as_number(x, f))
        return changed

    def _combo_handler(self, f):
        def changed(sender, args):
            if self._ready and sender.SelectedItem is not None:
                self._set(f, unicode(sender.SelectedItem))
        return changed

    def _check_handler(self, f):
        def changed(sender, args):
            if self._ready:
                self._set(f, bool(sender.IsChecked))
        return changed

    def _swatch_handler(self, f):
        def click(sender, args):
            cur = self._values()[f["k"]]
            nxt = SWATCHES[(SWATCHES.index(cur) + 1) % len(SWATCHES)] if cur in SWATCHES else SWATCHES[0]
            sender.Background = _brush(nxt)
            self._set(f, nxt)
        return click

    # --- the openings table ---
    def _add_table(self, f, v):
        rows = v[f["k"]]
        panel = StackPanel()
        head = Grid()
        for i in range(len(f["cols"]) + 1):
            cd = ColumnDefinition()
            cd.Width = GridLength(1, GridUnitType.Star) if i < len(f["cols"]) else GridLength(30)
            head.ColumnDefinitions.Add(cd)
        for i, c in enumerate(f["cols"]):
            t = TextBlock()
            t.Text = c[1]
            t.Opacity = 0.6
            t.FontSize = 11
            t.SetResourceReference(TextBlock.ForegroundProperty, "BrushTextPrimary")
            Grid.SetColumn(t, i)
            head.Children.Add(t)
        panel.Children.Add(head)
        for ri, r in enumerate(rows):
            line = Grid()
            line.Margin = Thickness(0, 2, 0, 2)
            for i in range(len(f["cols"]) + 1):
                cd = ColumnDefinition()
                cd.Width = GridLength(1, GridUnitType.Star) if i < len(f["cols"]) else GridLength(30)
                line.ColumnDefinitions.Add(cd)
            for ci, c in enumerate(f["cols"]):
                if isinstance(c[2], list):
                    ctl = ComboBox()
                    ctl.Style = self.FindResource("ComboBoxStyle")
                    for o in c[2]:
                        ctl.Items.Add(o)
                    ctl.SelectedIndex = c[2].index(r[c[0]]) if r[c[0]] in c[2] else 0
                    ctl.SelectionChanged += self._cell_handler(rows, ri, c, True)
                else:
                    ctl = TextBox()
                    ctl.Style = self.FindResource("TextBoxStyle")
                    ctl.Text = unicode(r[c[0]])
                    ctl.TextChanged += self._cell_handler(rows, ri, c, False)
                ctl.Margin = Thickness(0, 0, 4, 0)
                Grid.SetColumn(ctl, ci)
                line.Children.Add(ctl)
            rm = Button()
            rm.Content = u"×"
            rm.Style = self.FindResource("SecondaryButtonStyle")
            rm.Click += self._remove_handler(rows, ri)
            Grid.SetColumn(rm, len(f["cols"]))
            line.Children.Add(rm)
            panel.Children.Add(line)
        add = Button()
        add.Content = u"Add opening"
        add.Style = self.FindResource("SecondaryButtonStyle")
        add.Margin = Thickness(0, 6, 0, 0)
        add.HorizontalAlignment = HorizontalAlignment.Left
        add.Click += self._add_handler(rows, f)
        panel.Children.Add(add)
        self.form_panel.Children.Add(panel)

    def _cell_handler(self, rows, ri, col, is_combo):
        def changed(sender, args):
            if not self._ready or ri >= len(rows):
                return
            if is_combo:
                if sender.SelectedItem is not None:
                    rows[ri][col[0]] = unicode(sender.SelectedItem)
            else:
                x = _num(sender.Text)
                rows[ri][col[0]] = x if x is not None else float("nan")
            self._refresh()
        return changed

    def _remove_handler(self, rows, ri):
        def click(sender, args):
            if ri < len(rows):
                del rows[ri]
            self._build_form()
        return click

    def _add_handler(self, rows, f):
        def click(sender, args):
            new = dict(rows[-1]) if rows else dict(f["d"][0])
            new["x"] = min(new["x"] + 1000, f["cols"][0][3])
            rows.append(new)
            self._build_form()
        return click

    # --- refresh: enable state, outputs, banner, drawing, calculations ---
    def _refresh(self):
        if not self._ready:
            return
        v, g = self._values(), self._geo()
        for key, (row, ctl, f) in self._rows.items():
            on = sp.dep(v, f, g)
            row.Opacity = 1.0 if on else 0.45
            if f["t"] in ("n", "t", "s"):
                ctl.IsEnabled = on
            if f["t"] == "o":
                sp.CTX[0] = self.st
                ctl.Text = unicode(f["f"](v, g))
            if f["t"] == "n":
                bad = on and sp.is_bad(v[key], f)
                ctl.SetResourceReference(Control.BorderBrushProperty,
                                         "BrushDanger" if bad else "BrushBorderDefault")
        if self._banner is not None:
            self._set_banner(v, g)
        errs = sp.validate(self.st)
        if errs:
            self._status(u"%d value(s) out of range: %s" % (len(errs), errs[0]), True)
        else:
            self._status(u"All values valid")
        self.apply_btn.IsEnabled = not errs
        self.update_btn.IsEnabled = not errs
        self._draw()
        self._calcs()

    def _set_banner(self, v, g):
        prov = 0.0
        for f in self._fields():
            if f.get("k") == "prov":
                prov = float(f["f"](v, g))
        ok = prov >= v["req"]
        b, t = self._banner
        t.Text = u"Provided area meets the required area" if ok else u"Provided area is below the required area"
        b.Background = _brush(u"#14301c" if ok else u"#3a2e10")
        t.Foreground = _brush(u"#3fb950" if ok else u"#d29922")

    # --- the drawings ---
    def _draw(self):
        self.view_tabs.Children.Clear()
        if self.host == u"All":
            self.draw_host.Content = self._summary()
            return
        views = dr.draw_host(self.host, self.st)
        vi = self.view.get(self.host, 0)
        if vi >= len(views):
            vi = 0
        for i, vw in enumerate(views + [(u"All views",)]):
            idx = i if i < len(views) else -1
            b = self._item(vw[0].split(u",")[0].split(u"(")[0].strip(), self._view_handler(idx),
                           Thickness(12, 5, 12, 5), 4.0)
            self._mark(b, self.view.get(self.host, 0) == idx, False, True)
            b.BorderThickness = Thickness(0, 0, 0, 2)
            if self.view.get(self.host, 0) == idx:
                b.SetResourceReference(Border.BorderBrushProperty, "BrushPrimaryGreen")
            self.view_tabs.Children.Add(b)
        if self.view.get(self.host, 0) == -1:
            ug = UniformGrid()
            ug.Columns = 2 if len(views) > 1 else 1
            for vw in views:
                ug.Children.Add(self._pane(vw))
            self.draw_host.Content = ug
        else:
            self.draw_host.Content = self._pane(views[vi])

    def _view_handler(self, idx):
        def click(sender, args):
            self.view[self.host] = idx
            self._draw()
        return click

    def _pane(self, vw):
        title, w, h, shapes = vw
        box = Grid()
        box.Margin = Thickness(6)
        for hgt in (GridLength.Auto, GridLength(1, GridUnitType.Star)):
            rd = RowDefinition()
            rd.Height = hgt
            box.RowDefinitions.Add(rd)
        cap = TextBlock()
        cap.Text = title
        cap.HorizontalAlignment = HorizontalAlignment.Center
        cap.Opacity = 0.6
        cap.FontSize = 12
        cap.SetResourceReference(TextBlock.ForegroundProperty, "BrushTextPrimary")
        box.Children.Add(cap)
        vb = Viewbox()
        vb.Stretch = Stretch.Uniform
        Grid.SetRow(vb, 1)
        canvas = Canvas()
        canvas.Width = w
        canvas.Height = h
        self._paint(canvas, shapes, 1.0)
        vb.Child = canvas
        last = [1.0]
        if not hasattr(self, "_zoom"):
            self._zoom = {}
        # keyed by the view's name alone: the caption's counts change with the settings and would reset the zoom
        zs = self._zoom.setdefault(self.host + u"|" + title.split(u",")[0].split(u"(")[0].strip(), [1.0, 0.0, 0.0])

        def resized(sender, args):
            """Keep text and thin lines the same size on screen whatever the zoom."""
            if vb.ActualWidth < 1 or vb.ActualHeight < 1:
                return
            scale = min(vb.ActualWidth / w, vb.ActualHeight / h) * zs[0]
            if abs(scale - last[0]) / last[0] > 0.03:
                last[0] = scale
                canvas.Children.Clear()
                self._paint(canvas, shapes, scale, zs[0])
        vb.SizeChanged += resized
        # --- zoom: wheel zooms at the pointer (1x = whole drawing, up to ZOOM_MAX), drag pans, double-click resets ---
        area = Grid()
        area.ClipToBounds = True
        area.Background = Brushes.Transparent
        area.ToolTip = u"Scroll to zoom, drag to move, double-click to reset"
        Grid.SetRow(area, 1)
        Grid.SetRow(vb, 0)
        sc, tr = ScaleTransform(1.0, 1.0), TranslateTransform(0.0, 0.0)
        tg = TransformGroup()
        tg.Children.Add(sc)
        tg.Children.Add(tr)
        vb.RenderTransform = tg
        drag = [None]

        def apply():
            z = max(ZOOM_MIN, min(ZOOM_MAX, zs[0]))
            zs[0] = z
            if area.ActualWidth >= 1.0 and area.ActualHeight >= 1.0:     # not laid out yet: keep the saved pan
                zs[1] = max(area.ActualWidth * (1 - z), min(0.0, zs[1]))
                zs[2] = max(area.ActualHeight * (1 - z), min(0.0, zs[2]))
            sc.ScaleX = sc.ScaleY = z
            tr.X, tr.Y = zs[1], zs[2]
            resized(None, None)                    # lines and text keep their size on screen

        def wheel(sender, args):
            pt = args.GetPosition(area)
            old = zs[0]
            new = max(ZOOM_MIN, min(ZOOM_MAX, old * (1.2 ** (args.Delta / 120.0))))
            zs[1] = pt.X - (pt.X - zs[1]) * new / old
            zs[2] = pt.Y - (pt.Y - zs[2]) * new / old
            zs[0] = new
            apply()
            args.Handled = True

        def down(sender, args):
            if args.ClickCount == 2:
                zs[0], zs[1], zs[2] = 1.0, 0.0, 0.0
                apply()
                return
            drag[0] = args.GetPosition(area)
            area.CaptureMouse()

        def move(sender, args):
            if drag[0] is None:
                return
            pt = args.GetPosition(area)
            zs[1] += pt.X - drag[0].X
            zs[2] += pt.Y - drag[0].Y
            drag[0] = pt
            apply()

        def up(sender, args):
            drag[0] = None
            area.ReleaseMouseCapture()
        area.MouseWheel += wheel
        area.MouseLeftButtonDown += down
        area.MouseMove += move
        area.MouseLeftButtonUp += up
        area.SizeChanged += (lambda sender, args: apply())
        area.Children.Add(vb)
        box.Children.Add(area)
        apply()
        return box

    def _paint(self, canvas, shapes, scale=1.0, zoom=1.0):
        boost = zoom ** -1.5                  # bars keep their size-for-diameter at full view, and get thinner on screen as you zoom in
        for s in shapes:
            k = s[0]
            if k == "line":
                ln = Line()
                ln.X1, ln.Y1, ln.X2, ln.Y2 = s[1], s[2], s[3], s[4]
                ln.Stroke = _brush(s[5])
                ln.StrokeThickness = 1.0 / scale if s[7] else max(0.8 / scale, s[6]) * boost
                canvas.Children.Add(ln)
            elif k == "rect":
                r = Rectangle()
                r.Width, r.Height = max(0.0, s[3]), max(0.0, s[4])
                Canvas.SetLeft(r, s[1])
                Canvas.SetTop(r, s[2])
                r.Stroke = _brush(s[5])
                r.StrokeThickness = 1.0 / scale
                if s[6]:
                    r.Fill = _brush(s[6])
                if s[7]:
                    r.StrokeDashArray = DoubleCollection([4.0, 3.0])
                canvas.Children.Add(r)
            elif k == "circle":
                e = Ellipse()
                rr = s[3] * boost
                e.Width = e.Height = rr * 2
                Canvas.SetLeft(e, s[1] - rr)
                Canvas.SetTop(e, s[2] - rr)
                e.Fill = _brush(s[4])
                canvas.Children.Add(e)
            elif k == "ring":
                e = Ellipse()
                e.Width = e.Height = s[3] * 2
                Canvas.SetLeft(e, s[1] - s[3])
                Canvas.SetTop(e, s[2] - s[3])
                e.Stroke = _brush(s[4])
                e.StrokeThickness = 1.5
                canvas.Children.Add(e)
            elif k == "fpoly":
                pg = Polygon()
                pts = PointCollection()
                for pt in s[1]:
                    pts.Add(Point(pt[0], pt[1]))
                pg.Points = pts
                pg.Stroke = _brush(s[2])
                pg.StrokeThickness = 1.0 / scale
                pg.Fill = _brush(s[3])
                canvas.Children.Add(pg)
            elif k == "poly":
                pl = Polyline()
                pts = PointCollection()
                for pt in s[1]:
                    pts.Add(Point(pt[0], pt[1]))
                pl.Points = pts
                pl.Stroke = _brush(s[2])
                pl.StrokeThickness = s[3] * boost
                canvas.Children.Add(pl)
            else:
                self._text(canvas, s, scale)

    def _text(self, canvas, s, scale=1.0):
        t = TextBlock()
        t.Text = s[3]
        t.FontSize = 11.5 / scale
        t.Foreground = _brush(u"#c9ced6")
        t.Measure(Size(1000.0, 100.0))
        w, h = t.DesiredSize.Width, t.DesiredSize.Height
        x, y, anchor = s[1], s[2], s[4]
        left = x - w / 2.0 if anchor == u"middle" else (x - w if anchor == u"end" else x)
        Canvas.SetLeft(t, left)
        Canvas.SetTop(t, y - h / 2.0 - 1)
        if s[5]:
            t.RenderTransformOrigin = Point(0.5, 0.5)
            t.RenderTransform = RotateTransform(-90)
            Canvas.SetLeft(t, x - w / 2.0)
        canvas.Children.Add(t)

    # --- "All hosts" summary and the calculations strip ---
    def _summary(self):
        hs, c = self.st["All"]["hosts"], self.st["All"]["cov"]
        lines = []
        inc = [h for h in sp.HOSTS[:-1] if hs.get("i" + h)]
        lines.append(u"%d of %d hosts included" % (len(inc), len(sp.HOSTS) - 1))
        lines.append(u"Mode: %s" % hs["mode"])
        lines.append(u"Standard: %s" % self.st["All"]["std"]["std"])
        lines.append(u"Hand-edited bars: %s" % self.st["All"]["upd"]["hand"])
        lines.append(u"Bars update automatically: %s" % (u"yes" if self.st["All"]["upd"]["auto"] else u"no"))
        lines.append(u"")
        lines.append(u"Cover (mm), %s" % (u"from All hosts" if c["link"] else u"set per host"))
        for h in [x for x in sp.HOSTS[:-1] if any(c[0] == x for c in sp.COVKEYS)]:
            parts = []
            for hh, gk, _key, label in sp.COVKEYS:
                if hh == h:
                    parts.append(u"%s %s" % (label.lower(), self.st[h]["geo"][gk]))
            lines.append(u"%s%s: %s" % (h, u"" if hs.get("i" + h) else u" (off)", u", ".join(parts)))
        t = TextBlock()
        t.Text = u"\n".join(lines)
        t.LineHeight = 22
        t.Margin = Thickness(10)
        t.SetResourceReference(TextBlock.ForegroundProperty, "BrushTextPrimary")
        return t

    def _calcs(self):
        """Every calculated value of the host, in a strip under the drawing."""
        self.calc_panel.Children.Clear()
        if self.host == u"All":
            return
        if self.host == u"Stair":
            for label, val, unit in sp.stair_info(self.st):
                t = TextBlock()
                t.Text = u"%s: %s %s" % (label, val, unit)
                t.Margin = Thickness(0, 0, 18, 2)
                t.FontSize = 11
                t.SetResourceReference(TextBlock.ForegroundProperty, "BrushTextPrimary")
                self.calc_panel.Children.Add(t)
        for sec, fields in sp.SPEC[self.host]["sec"].items():
            for f in fields:
                if f.get("t") != "o" or f.get("k") == "state":
                    continue
                sp.CTX[0] = self.st
                val = f["f"](self.st[self.host][sec], self._geo())
                t = TextBlock()
                t.Text = u"%s: %s %s" % (f["l"], val, f.get("u", u""))
                t.Margin = Thickness(0, 0, 18, 2)
                t.FontSize = 11
                t.SetResourceReference(TextBlock.ForegroundProperty, "BrushTextPrimary")
                self.calc_panel.Children.Add(t)

    # --- buttons ---
    def reset_clicked(self, sender, args):
        fresh = sp.defaults(self.host)
        self.st[self.host] = fresh
        sp.sync_covers(self.st)
        sp.sync_lap(self.st)
        self._build_form()

    def load_clicked(self, sender, args):
        from Microsoft.Win32 import OpenFileDialog
        d = OpenFileDialog()
        d.Title = u"Load a template or settings file"
        d.Filter = u"JSON (*.json)|*.json"
        d.InitialDirectory = TEMPLATES
        if not d.ShowDialog():
            return
        data = _read_json(d.FileName)
        if not isinstance(data, dict):
            self._status(u"That file is not valid settings JSON", True)
            return
        sp.merge_settings(self.st, data)
        self._build_form()
        self._status(u"Template loaded")

    def save_clicked(self, sender, args):
        from Microsoft.Win32 import SaveFileDialog
        d = SaveFileDialog()
        d.Title = u"Save the settings as a template"
        d.Filter = u"JSON (*.json)|*.json"
        d.InitialDirectory = TEMPLATES
        d.FileName = u"template"
        if not d.ShowDialog():
            return
        _write_json(d.FileName, self.st)
        self._status(u"Template saved")

    def export_clicked(self, sender, args):
        from Microsoft.Win32 import SaveFileDialog
        d = SaveFileDialog()
        d.Title = u"Export what the Revit tool receives"
        d.Filter = u"JSON (*.json)|*.json"
        d.FileName = u"rebar-settings"
        if not d.ShowDialog():
            return
        _write_json(d.FileName, sp.payload(self.st))
        self._status(u"Exported")

    def refresh_after_detect(self):
        go = getattr(self, "goto", None)
        self.goto = None
        if go and go != self.host:
            self.host = go
            self._show_host()
        else:
            self._build_form()
        self._status(self.note)
        self.note = None

    def pick_clicked(self, sender, args):
        self.action = "pick"
        self.Hide()

    def stair_import_clicked(self, sender, args):
        self.action = "stair_import"
        self.Hide()

    def detect_clicked(self, sender, args):
        self.action = "detect"
        self.Hide()

    def update_clicked(self, sender, args):
        self.action = "update"
        self.Hide()

    def apply_clicked(self, sender, args):
        self.action = "apply"
        self.Hide()

    def close_clicked(self, sender, args):
        self.action = None
        self.Close()


def System_TextTrimming_Ellipsis():
    from System.Windows import TextTrimming
    return TextTrimming.CharacterEllipsis


# ── APPLYING ────────────────────────────────────────────────────────────────

def run_action(window, action):
    """Apply: save the settings, write what the Revit layer receives, then make
    the bars of the host that is open (the hosts wired in revit_apply). Returns
    True when the window should close."""
    from Autodesk.Revit.Exceptions import OperationCanceledException
    if action == "pick":
        try:
            import revit_apply
            got = revit_apply.pick_targets(window.host, window.settings())
            if got:
                n, saved, geo = got
                if saved and saved.get("host") in sp.HOSTS:
                    sp.merge_settings(window.settings(), {"hosts": {saved["host"]: saved["data"]}})
                    if geo and "shape" in window.settings()[saved["host"]]["geo"] and saved["host"] == window.host:
                        gg = window.settings()[saved["host"]]["geo"]       # the outline always comes from the model
                        for k, v in geo[1].items():
                            if k == "shape" or geo[1].get("shape"):
                                gg[k] = v
                    if geo and saved["host"] == window.host:                # openings always come from the model
                        sec = window.settings()[window.host]
                        if "op" in sec:
                            sec["op"]["rows"] = geo[0]
                    window.goto = saved["host"]
                    window.note = u"Picked %d element(s); loaded the bar settings saved on the first, cutouts read from the model" % n
                elif geo:
                    rows, size = geo
                    sec = window.settings()[window.host]
                    if "op" in sec:
                        sec["op"]["rows"] = rows
                    for k, v in size.items():
                        if k in sec["geo"]:
                            sec["geo"][k] = v
                    window.note = u"Picked %d element(s); no saved bars on the first, size and cutouts read from it" % n
                else:
                    window.note = u"Picked %d element(s); nothing saved on the first yet, Apply uses this window" % n
        except OperationCanceledException:
            pass
        except Exception as err:
            dlg.message(u"The pick failed: %s" % err, title=TITLE)
        return False
    if action == "stair_import":
        try:
            import revit_apply
            values, notes = revit_apply.import_stair()
            geo = window.settings()["Stair"]["geo"]
            for k, v in values.items():
                if k in geo:
                    geo[k] = v
            window.note = u"Stair setout copied from the model: " + u"; ".join(notes)
        except OperationCanceledException:
            pass
        except ValueError as err:
            dlg.message(unicode(err), title=TITLE)
        except Exception as err:
            dlg.message(u"The stair could not be read: %s" % err, title=TITLE)
        return False
    if action == "detect":
        try:
            import revit_apply
            got = revit_apply.detect_openings(window.host, window.settings())
            if got:
                rows, size = got
                sec = window.settings()[window.host]
                sec["op"]["rows"] = rows
                for k, v in size.items():
                    if k in sec["geo"]:
                        sec["geo"][k] = v
                window.note = u"Updated: %d cutout(s) read from the model, size too" % len(rows)
        except OperationCanceledException:
            pass
        except Exception as err:
            dlg.message(u"The cutouts could not be read: %s" % err, title=TITLE)
        return False
    if window.host == u"All":
        # nothing to make here: the standard covers are saved, and each host takes them when its bars are applied
        sp.sync_covers(window.settings())
        _save_settings(window.settings())
        window.note = u"Standard covers saved. Each host uses them when you apply its bars to elements."
        return False
    if window.host == u"Stair":
        geo = window.settings()["Stair"]["geo"]
        if (geo["act"] == u"Make the stair only" and window.settings()["Stair"]["ft"]["on"]
                and dlg.confirm(u"Apply is set to 'Make the stair only', so the footing and bars will be left "
                                u"out.\n\nAdd the footing and bars as well?", title=TITLE, yes=u"Add them", no=u"Stair only")):
            geo["act"] = u"Make the stair and reinforce it"
    _save_settings(window.settings())
    errs = sp.validate(window.settings())
    if errs:
        dlg.message(u"Fix this first: %s" % errs[0], title=TITLE)
        return False
    try:
        _write_json(PAYLOAD, sp.payload(window.settings()))
    except Exception:
        pass
    try:
        import revit_apply
        if action == "update":
            done = bool(revit_apply.update_stair(window.settings()))
        else:
            done = bool(revit_apply.apply_host(window.host, window.settings()))
        if done and window.host == u"Wall":
            for note in revit_apply.LAST_NOTES:                 # the bars are placed; this only tells the face cover
                dlg.message(note, title=TITLE)
        return done
    except OperationCanceledException:
        return False                    # ESC: back to the window
    except ValueError as err:
        dlg.message(unicode(err), title=TITLE)
    except Exception as err:
        dlg.message(u"The bars could not be made, nothing was changed: %s" % err, title=TITLE)
    return False


def main():
    window = NewRebarWindow()
    while True:
        window.action = None
        window.ShowDialog()
        action = window.action
        if action is None:
            break
        done = run_action(window, action)
        if getattr(window, "note", None):
            window.refresh_after_detect()
        if done:
            break
    _save_settings(window.settings())


if __name__ == "__main__":
    main()
