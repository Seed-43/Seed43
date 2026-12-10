# -*- coding: utf-8 -*-
import math

from Autodesk.Revit.DB import (
    Curve,
    CurveElement,
    Edge,
    ElementId,
    Grid,
    Instance,
    Line,
    LocationCurve,
    ReferencePlane,
    RevitLinkInstance,
)

# ── LINES FROM PICKED REFERENCES ──────────────────────────────────────────────

def linked_target(doc, ref):
    """Return (link instance, element in the link) for a pick inside a linked
    model, or (None, None) for a pick in this model."""
    el = doc.GetElement(ref)
    if not isinstance(el, RevitLinkInstance):
        return None, None
    if ref.LinkedElementId == ElementId.InvalidElementId:
        return None, None
    link_doc = el.GetLinkDocument()
    if link_doc is None:
        return None, None
    return el, link_doc.GetElement(ref.LinkedElementId)


def linked_curve(link, linked_el, ref):
    """Return the picked line of an element in a linked model, in host
    coordinates, or None when the pick is a face or anything else.

    Edges come from the element's geometry; grids, reference planes, lines
    and whole linear elements (beams, walls) from their own curve.
    """
    curve = None
    if isinstance(linked_el, Grid):
        curve = linked_el.Curve
    elif isinstance(linked_el, ReferencePlane):
        curve = Line.CreateBound(linked_el.BubbleEnd, linked_el.FreeEnd)
    elif isinstance(linked_el, CurveElement):
        curve = linked_el.GeometryCurve
    else:
        try:
            geo = linked_el.GetGeometryObjectFromReference(
                ref.CreateReferenceInLink())
        except Exception:
            geo = None
        if isinstance(geo, Edge):
            curve = geo.AsCurve()
        elif isinstance(geo, Curve):
            curve = geo
        elif geo is None and isinstance(linked_el.Location, LocationCurve):
            curve = linked_el.Location.Curve
    if curve is None:
        return None
    return curve.CreateTransformed(link.GetTotalTransform())


def read_ref_line(doc, ref, tol=0.005):
    """Return (start, end, straight) for a picked reference, in this model's
    coordinates, whether it is in this model or in a linked one.

    Grids, reference planes and model or detail lines give their line; an
    edge of any element gives the edge; a face, or an edge that is vertical
    in plan, gives a point (start == end, not straight). Raises ValueError
    when nothing can be read.
    """
    el = doc.GetElement(ref)
    hit = ref.GlobalPoint
    curve = None
    link, linked_el = linked_target(doc, ref)
    if linked_el is not None:
        curve = linked_curve(link, linked_el, ref)
    elif isinstance(el, Grid):
        curve = el.Curve
    elif isinstance(el, ReferencePlane):
        curve = Line.CreateBound(el.BubbleEnd, el.FreeEnd)
    elif isinstance(el, CurveElement):
        curve = el.GeometryCurve
    else:
        try:
            geo = el.GetGeometryObjectFromReference(ref)
        except Exception:
            geo = None
        if isinstance(geo, Edge):
            curve = geo.AsCurve()
        elif isinstance(geo, Curve):
            curve = geo
        # NOTE: an edge of a family instance can come back in the family's
        # own coordinates; move it to the model if that brings it to the
        # clicked point.
        if (curve is not None and hit is not None and
                isinstance(el, Instance) and curve.Distance(hit) > 0.01):
            moved = curve.CreateTransformed(el.GetTotalTransform())
            if moved.Distance(hit) < curve.Distance(hit):
                curve = moved
    if curve is None:
        if hit is None:
            raise ValueError(u"Could not read a line or point from that pick.")
        return (hit, hit, False)
    if not curve.IsBound:
        a = curve.Origin
        b = a + curve.Direction
    else:
        a, b = curve.GetEndPoint(0), curve.GetEndPoint(1)
    straight = isinstance(curve, Line)
    if straight and math.hypot(b.X - a.X, b.Y - a.Y) < tol:
        p = hit if hit is not None else a
        return (p, p, False)                # vertical edge: a point in plan
    return (a, b, straight)
