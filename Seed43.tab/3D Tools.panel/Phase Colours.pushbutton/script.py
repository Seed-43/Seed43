# -*- coding: utf-8 -*-
# "Phase Colours"
# "Seed43"
# """
# Colour-codes the active view by phase with three view filters that cover
# every filterable category, linked models included: New = blue, Existing to
# be demolished = red, Existing not demolished = green. Re-running updates
# the same filters rather than adding copies.
# """
from System.Collections.Generic import List

from pyrevit import revit, DB, forms


doc = revit.doc

# ── CONSTANTS ───────────────────────────────────────────────────────────────

BAR_TITLE = u"Phase Colours"

NAME_NEW = u"PHASE - NEW (Blue)"
NAME_DEMO = u"PHASE - EXISTING DEMO (Red)"
NAME_KEEP = u"PHASE - EXISTING NOT DEMO (Green)"

COLOUR_NEW = DB.Color(0, 90, 255)
COLOUR_DEMO = DB.Color(255, 0, 0)
COLOUR_KEEP = DB.Color(0, 170, 0)

PHASE_NAME_NEW = u"New Construction"
PHASE_NAME_EXISTING = u"Existing"
PHASE_FILTER_SHOW_ALL = u"Show All"

MODE_ALL = u"All elements"
MODE_LINKS = u"Linked files only"

# ── HELPERS (private to this file) ──────────────────────────────────────────

def _eid(element_id):
    """Element id as a number, across the 2024 ElementId 64-bit change."""
    try:
        return element_id.Value
    except AttributeError:
        return element_id.IntegerValue


def _find_phases():
    """Return (existing_id, new_id) from the host phases.

    Matched by name first; if the project renames them, fall back to the
    first phase as Existing and the last as New.
    """
    phases = list(doc.Phases)
    by_name = dict((p.Name, p.Id) for p in phases)
    existing = by_name.get(PHASE_NAME_EXISTING)
    new = by_name.get(PHASE_NAME_NEW)
    if existing is None or new is None:
        if len(phases) < 2:
            return None, None
        existing, new = phases[0].Id, phases[-1].Id
    return existing, new


def _categories_with_phases():
    """Filterable categories that expose both Phase Created and Demolished."""
    created = _eid(DB.ElementId(DB.BuiltInParameter.PHASE_CREATED))
    demolished = _eid(DB.ElementId(DB.BuiltInParameter.PHASE_DEMOLISHED))
    cats = List[DB.ElementId]()
    for cat_id in DB.ParameterFilterUtilities.GetAllFilterableCategories():
        one = List[DB.ElementId]()
        one.Add(cat_id)
        params = set(_eid(p) for p in
                     DB.ParameterFilterUtilities
                     .GetFilterableParametersInCommon(doc, one))
        if created in params and demolished in params:
            cats.Add(cat_id)
    return cats


def _solid_fill_id():
    for pattern in DB.FilteredElementCollector(doc).OfClass(
            DB.FillPatternElement):
        if pattern.GetFillPattern().IsSolidFill:
            return pattern.Id
    return DB.ElementId.InvalidElementId


def _overrides(colour, solid_id):
    """Solid colour on surface and cut; lines are left as they are."""
    ogs = DB.OverrideGraphicSettings()
    ogs.SetSurfaceForegroundPatternId(solid_id)
    ogs.SetSurfaceForegroundPatternColor(colour)
    ogs.SetCutForegroundPatternId(solid_id)
    ogs.SetCutForegroundPatternColor(colour)
    return ogs


def _host_phase_elements(view):
    """Host elements in the view that a phase filter could colour.

    The link instances themselves are left out: an element override on one
    changes how the whole linked model is drawn.
    """
    link_cat = _eid(DB.ElementId(DB.BuiltInCategory.OST_RvtLinks))
    for el in DB.FilteredElementCollector(doc, view.Id)             .WhereElementIsNotElementType():
        cat = el.Category
        if cat is None or _eid(cat.Id) == link_cat or not el.HasPhases():
            continue
        yield el


def _set_host_colours(view, show):
    """Switch the phase colours off or back on for host elements.

    NOTE: filters cannot tell host from linked elements, and an element
    override beats a filter override, so each host element gets its surface
    and cut fill patterns switched off in this view. Switching back on only
    touches elements with exactly that signature (both fills off). Elements
    added to the host later pick the colours up until the tool is run again.
    """
    changed = 0
    for el in _host_phase_elements(view):
        try:
            ogs = view.GetElementOverrides(el.Id)
            off = (not ogs.IsSurfaceForegroundPatternVisible
                   and not ogs.IsCutForegroundPatternVisible)
            if show == off:
                ogs.SetSurfaceForegroundPatternVisible(show)
                ogs.SetCutForegroundPatternVisible(show)
                view.SetElementOverrides(el.Id, ogs)
                changed += 1
        except Exception:
            pass  # element cannot take a view override; leave it
    return changed


# ── CORE LOGIC ──────────────────────────────────────────────────────────────

def _filter_definitions(existing_id, new_id):
    """The three filters as (name, element filter, colour)."""
    created = DB.ElementId(DB.BuiltInParameter.PHASE_CREATED)
    demolished = DB.ElementId(DB.BuiltInParameter.PHASE_DEMOLISHED)
    rule = DB.ParameterFilterRuleFactory

    def _all(*rules):
        rules_list = List[DB.FilterRule]()
        for r in rules:
            rules_list.Add(r)
        return DB.ElementParameterFilter(rules_list)

    return [
        (NAME_NEW, _all(rule.CreateEqualsRule(created, new_id)), COLOUR_NEW),
        (NAME_DEMO, _all(rule.CreateEqualsRule(demolished, new_id)),
         COLOUR_DEMO),
        # Existing, and not demolished in the new phase.
        (NAME_KEEP,
         _all(rule.CreateEqualsRule(created, existing_id),
              DB.FilterInverseRule(
                  rule.CreateEqualsRule(demolished, new_id))),
         COLOUR_KEEP),
    ]


def _upsert_filter(name, element_filter, cats):
    """Create the filter, or update it in place if it already exists."""
    for f in DB.FilteredElementCollector(doc).OfClass(
            DB.ParameterFilterElement):
        if f.Name == name:
            f.SetCategories(cats)
            f.SetElementFilter(element_filter)
            return f
    pf = DB.ParameterFilterElement.Create(doc, name, cats)
    pf.SetElementFilter(element_filter)
    return pf


def _template_of(view):
    """The view's template, or None when it has none."""
    if view.ViewTemplateId == DB.ElementId.InvalidElementId:
        return None
    return doc.GetElement(view.ViewTemplateId)


def _target_for(view, builtin):
    """The element that owns a setting: the template if it controls it."""
    template = _template_of(view)
    if template is not None:
        controlled = set(_eid(i) for i in template.GetTemplateParameterIds())
        if _eid(DB.ElementId(builtin)) in controlled:
            return template
    return view


def _set_view_phase(view, new_id):
    """Show the view as of the new phase with every status visible."""
    owner = _target_for(view, DB.BuiltInParameter.VIEW_PHASE)
    param = owner.get_Parameter(DB.BuiltInParameter.VIEW_PHASE)
    if param is not None and not param.IsReadOnly:
        param.Set(new_id)
    owner = _target_for(view, DB.BuiltInParameter.VIEW_PHASE_FILTER)
    param = owner.get_Parameter(DB.BuiltInParameter.VIEW_PHASE_FILTER)
    if param is not None and not param.IsReadOnly:
        for pf in DB.FilteredElementCollector(doc).OfClass(DB.PhaseFilter):
            if pf.Name == PHASE_FILTER_SHOW_ALL:
                param.Set(pf.Id)
                return


# ── UI / ENTRY POINT ────────────────────────────────────────────────────────

def main():
    view = doc.ActiveView
    if not view.AreGraphicsOverridesAllowed():
        forms.alert(u"This kind of view (sheet, schedule, legend) cannot "
                    u"take filter overrides. Open a plan, section, "
                    u"elevation or 3D view.", title=BAR_TITLE)
        return
    # NOTE: a template that controls Filters would overwrite anything set on
    # the view, so the filters go on the template instead (every view using
    # it gets the colours).
    target = _target_for(view, DB.BuiltInParameter.VIS_GRAPHICS_FILTERS)
    mode = forms.CommandSwitchWindow.show(
        [MODE_ALL, MODE_LINKS],
        message=u"Colour by phase - which elements?")
    if mode is None:
        return
    existing_id, new_id = _find_phases()
    if existing_id is None:
        forms.alert(u"The project needs at least two phases.",
                    title=BAR_TITLE)
        return

    cats = _categories_with_phases()
    solid_id = _solid_fill_id()
    t = DB.Transaction(doc, u"Phase Colours")
    t.Start()
    try:
        for name, element_filter, colour in _filter_definitions(
                existing_id, new_id):
            pf = _upsert_filter(name, element_filter, cats)
            if not target.IsFilterApplied(pf.Id):
                target.AddFilter(pf.Id)
            target.SetFilterVisibility(pf.Id, True)
            target.SetFilterOverrides(pf.Id, _overrides(colour, solid_id))
        _set_view_phase(view, new_id)
        _set_host_colours(view, mode == MODE_ALL)
        t.Commit()
    except Exception as err:
        t.RollBack()
        forms.alert(u"Could not apply the phase colours:\n\n{}".format(err),
                    title=BAR_TITLE)
        return
    forms.toast(u"Phase colours applied to {} ({})".format(target.Name, mode),
                title=BAR_TITLE)


main()
