# -*- coding: utf-8 -*-
"""The Drossbach duct as loadable families you can place in the model.

Drossbach duct (Construction Techniques Ltd, data sheet June 2013) is corrugated 0.30 mm galvanised steel duct,
standard length 6.0 m, used to form pockets for starter bars, precast connections and post-tensioning. The
families are a plain cylinder of the duct's outside diameter (over the ribs):

  Drossbach Duct - Column   Structural Columns: stands between a base and a top level (vertical ducts in walls)
  Drossbach Duct - Beam     Structural Framing: runs between two points (horizontal or sloping ducts)

One type per catalogue size, named by the internal diameter ("Drossbach 51"), with the type parameters
Internal Diameter and Outside Diameter and a material. The family is built here from the family template, so
nothing has to be shipped; save it from the family editor if you want a copy on disk.
"""
import os

from Autodesk.Revit import DB

__all__ = ["COLUMN", "BEAM", "SIZES", "type_name", "build_column", "build_beam", "ensure_family"]

# ── CONSTANTS ───────────────────────────────────────────────────────────────

COLUMN = u"Drossbach Duct - Column"
BEAM = u"Drossbach Duct - Beam"
MM = 304.8
# internal diameter -> outside diameter over the ribs, mm (the data sheet's "Available Sizes")
SIZES = [(33, 38), (36, 41), (39, 44), (42, 47), (45, 50), (48, 53), (51, 56), (54, 59), (57, 61), (60, 67),
         (63, 70), (66, 73), (69, 76), (72, 79), (75, 82), (78, 85), (81, 88), (85, 92), (90, 97), (95, 102),
         (102, 107), (107, 114)]
MATERIAL = u"Drossbach Galvanised Steel"


def type_name(internal):
    return u"Drossbach %d" % internal


# ── HELPERS (private to this file) ──────────────────────────────────────────

def _template(app, kind):
    """The metric family template for Structural Columns or Structural Framing - Beams and Braces."""
    want = u"structural column.rft" if kind == u"column" else u"structural framing - beams and braces.rft"
    best = None
    root = app.FamilyTemplatePath
    if not root or not os.path.isdir(root):
        return None
    for folder, _, files in os.walk(root):
        for f in files:
            low = f.lower()
            if low.endswith(want):
                rank = 0 if low.startswith("metric") else 1
                if best is None or rank < best[0]:
                    best = (rank, os.path.join(folder, f))
    return best[1] if best else None


def _view(fdoc, vtype, direction=None):
    for v in DB.FilteredElementCollector(fdoc).OfClass(DB.View):
        if v.IsTemplate or v.ViewType != vtype:
            continue
        if direction is None or v.ViewDirection.IsAlmostEqualTo(direction):
            return v
    raise ValueError(u"The family template has no such view.")


def _plane(fdoc, name):
    for p in DB.FilteredElementCollector(fdoc).OfClass(DB.ReferencePlane):
        if p.Name == name:
            return p
    raise ValueError(u"The family template has no reference plane '%s'." % name)


def _level(fdoc, word):
    for lv in DB.FilteredElementCollector(fdoc).OfClass(DB.Level):
        if word in lv.Name:
            return lv
    raise ValueError(u"The family template has no level named like '%s'." % word)


def _param(fm, name, instance=False):
    p = fm.get_Parameter(name)
    if p is not None:
        return p
    return fm.AddParameter(name, DB.GroupTypeId.Geometry, DB.SpecTypeId.Length, instance)


def _material(fdoc):
    for m in DB.FilteredElementCollector(fdoc).OfClass(DB.Material):
        if m.Name == MATERIAL:
            return m
    m = fdoc.GetElement(DB.Material.Create(fdoc, MATERIAL))
    m.Color = DB.Color(160, 166, 172)
    m.Shininess = 60
    return m


def _faces(solid, view):
    opt = DB.Options()
    opt.ComputeReferences = True
    opt.View = view
    out = []
    for g in solid.get_Geometry(opt):
        if isinstance(g, DB.Solid):
            out.extend(list(g.Faces))
    return out


def _align(fdoc, view, plane, face):
    ref = plane.GetPlaneReference() if isinstance(plane, DB.Level) else plane.GetReference()
    return fdoc.FamilyCreate.NewAlignment(view, ref, face.Reference)


def _add_types(fdoc, fm, p_in, p_out, p_mat=None, mat=None):
    """One type per catalogue size, with Internal Diameter and Outside Diameter set. Call after the
    solid's diameter dimension is labelled: labelling stamps the current type's value."""
    for i, (a, b) in enumerate(SIZES):
        tp = None
        for t in fm.Types:
            if t.Name == type_name(a):
                tp = t
        if tp is None:
            tp = fm.NewType(type_name(a))
        fm.CurrentType = tp
        fm.Set(p_in, a / MM)
        fm.Set(p_out, b / MM)
        if p_mat is not None:
            fm.Set(p_mat, mat.Id)
        _identity(fm)
        fdoc.Regenerate()


def _drop_blank_type(fm):
    """The template's unnamed starting type goes once the catalogue types exist."""
    for tp in list(fm.Types):
        if not tp.Name.strip():
            fm.CurrentType = tp
            fm.DeleteCurrentType()
            break


def _identity(fm):
    for name, val in ((u"Manufacturer", u"Construction Techniques Ltd"),
                      (u"Description", u"Drossbach corrugated duct, 0.30 mm galvanised steel, 6.0 m lengths")):
        p = fm.get_Parameter(name)
        if p is not None and not p.IsReadOnly:
            try:
                fm.Set(p, val)
            except Exception:
                pass


# ── BUILDERS ────────────────────────────────────────────────────────────────

def build_column(app):
    """The column family as an open, unsaved family document. Close it with Close(False) when done."""
    template = _template(app, u"column")
    if template is None:
        raise ValueError(u"The Structural Column family template was not found, so the duct family could not be made.")
    fdoc = app.NewFamilyDocument(template)
    t = DB.Transaction(fdoc, u"Build Drossbach duct column")
    try:
        t.Start()
        fm = fdoc.FamilyManager
        plan = _view(fdoc, DB.ViewType.FloorPlan)
        front = _view(fdoc, DB.ViewType.Elevation, DB.XYZ(0, -1, 0))
        low, up = _level(fdoc, u"Lower"), _level(fdoc, u"Upper")
        p_in, p_out = _param(fm, u"Internal Diameter"), _param(fm, u"Outside Diameter")
        mat = _material(fdoc)
        p_mat = fm.AddParameter(u"Duct Material", DB.GroupTypeId.Materials, DB.SpecTypeId.Reference.Material, False)
        # the round solid from the lower to the upper reference level, its diameter driven by Outside Diameter
        r = SIZES[6][1] / 2.0 / MM
        sketch = DB.SketchPlane.Create(fdoc, low.GetPlaneReference())
        loop = DB.CurveArray()
        loop.Append(DB.Arc.Create(DB.Plane.CreateByNormalAndOrigin(DB.XYZ.BasisZ, DB.XYZ.Zero), r, 0.0, 6.283185307179586))
        profile = DB.CurveArrArray()
        profile.Append(loop)
        solid = fdoc.FamilyCreate.NewExtrusion(True, profile, sketch, up.Elevation)
        fdoc.Regenerate()
        arcs = [m for m in (fdoc.GetElement(i) for i in solid.Sketch.GetAllElements())
                if hasattr(m, "GeometryCurve") and isinstance(m.GeometryCurve, DB.Arc)]
        dim = fdoc.FamilyCreate.NewDiameterDimension(plan, arcs[0].GeometryCurve.Reference, DB.XYZ(r * 2, r * 2, 0))
        dim.FamilyLabel = p_out
        fm.AssociateElementParameterToFamilyParameter(solid.get_Parameter(DB.BuiltInParameter.MATERIAL_ID_PARAM), p_mat)
        for f in _faces(solid, front):                       # the ends stay on the reference levels
            if isinstance(f, DB.PlanarFace) and abs(f.FaceNormal.Z) > 0.99:
                _align(fdoc, front, up if f.FaceNormal.Z > 0 else low, f)
        fdoc.Regenerate()
        _add_types(fdoc, fm, p_in, p_out, p_mat, mat)
        p_w, p_d = fm.get_Parameter(u"Width"), fm.get_Parameter(u"Depth")
        try:
            fm.SetFormula(p_w, u"Outside Diameter")
            fm.SetFormula(p_d, u"Outside Diameter")
        except Exception:
            pass
        _drop_blank_type(fm)
        fm.CurrentType = [tp for tp in fm.Types if tp.Name == type_name(51)][0]
        fdoc.Regenerate()
        t.Commit()
    except Exception:
        if t.GetStatus() == DB.TransactionStatus.Started:
            t.RollBack()
        fdoc.Close(False)
        raise
    return fdoc


def build_beam(app):
    """The beam family (Structural Framing): the cylinder runs between the template's Left and Right planes, so
    the placed length is the beam's length. Open, unsaved family document; close it with Close(False)."""
    template = _template(app, u"beam")
    if template is None:
        raise ValueError(u"The Structural Framing family template was not found, so the duct family could not be made.")
    fdoc = app.NewFamilyDocument(template)
    t = DB.Transaction(fdoc, u"Build Drossbach duct beam")
    try:
        t.Start()
        fm = fdoc.FamilyManager
        plan = _view(fdoc, DB.ViewType.FloorPlan)
        side = _view(fdoc, DB.ViewType.Elevation, DB.XYZ(1, 0, 0))
        left, right = _plane(fdoc, u"Left"), _plane(fdoc, u"Right")
        p_in, p_out = _param(fm, u"Internal Diameter"), _param(fm, u"Outside Diameter")
        mat = _material(fdoc)
        p_mat = fm.AddParameter(u"Duct Material", DB.GroupTypeId.Materials, DB.SpecTypeId.Reference.Material, False)
        for old in list(DB.FilteredElementCollector(fdoc).OfClass(DB.Extrusion)):
            fdoc.Delete(old.Id)                       # the template's sample beam
        half = left.BubbleEnd.X                      # the Left plane's x (negative)
        length = -2.0 * half
        r = SIZES[6][1] / 2.0 / MM
        sketch = DB.SketchPlane.Create(fdoc, DB.Plane.CreateByNormalAndOrigin(DB.XYZ.BasisX, DB.XYZ(half, 0, 0)))
        loop = DB.CurveArray()
        loop.Append(DB.Arc.Create(DB.Plane.CreateByNormalAndOrigin(DB.XYZ.BasisX, DB.XYZ(half, 0, 0)), r, 0.0, 6.283185307179586))
        profile = DB.CurveArrArray()
        profile.Append(loop)
        solid = fdoc.FamilyCreate.NewExtrusion(True, profile, sketch, length)
        fdoc.Regenerate()
        arcs = [m for m in (fdoc.GetElement(i) for i in solid.Sketch.GetAllElements())
                if hasattr(m, "GeometryCurve") and isinstance(m.GeometryCurve, DB.Arc)]
        dim = fdoc.FamilyCreate.NewDiameterDimension(side, arcs[0].GeometryCurve.Reference, DB.XYZ(half, r * 2, r * 2))
        dim.FamilyLabel = p_out
        fm.AssociateElementParameterToFamilyParameter(solid.get_Parameter(DB.BuiltInParameter.MATERIAL_ID_PARAM), p_mat)
        for f in _faces(solid, plan):                        # the ends follow the Left and Right planes
            if isinstance(f, DB.PlanarFace) and abs(f.FaceNormal.X) > 0.99:
                _align(fdoc, plan, left if f.FaceNormal.X < 0 else right, f)
        fdoc.Regenerate()
        _add_types(fdoc, fm, p_in, p_out, p_mat, mat)
        _drop_blank_type(fm)
        fm.CurrentType = [tp for tp in fm.Types if tp.Name == type_name(51)][0]
        fdoc.Regenerate()
        t.Commit()
    except Exception:
        if t.GetStatus() == DB.TransactionStatus.Started:
            t.RollBack()
        fdoc.Close(False)
        raise
    return fdoc


def save_all(app, folder):
    """Build both families and save them as .rfa files in the folder. Returns the paths. (Not from an MCP
    run guard, which blocks saving: run it from a button or the Revit MCP.)"""
    out = []
    for name, build in ((COLUMN, build_column), (BEAM, build_beam)):
        fdoc = build(app)
        try:
            path = os.path.join(folder, name + u".rfa")
            opt = DB.SaveAsOptions()
            opt.OverwriteExistingFile = True
            fdoc.SaveAs(path, opt)
            out.append(path)
        finally:
            fdoc.Close(False)
    return out


def ensure_family(doc, name=COLUMN):
    """The duct family in the project, built and loaded if it is not there. Call with no transaction open."""
    for f in DB.FilteredElementCollector(doc).OfClass(DB.Family):
        if f.Name == name:
            return f
    fdoc = (build_beam if name == BEAM else build_column)(doc.Application)
    try:
        family = fdoc.LoadFamily(doc)
    finally:
        fdoc.Close(False)
    t = DB.Transaction(doc, u"Drossbach duct family")
    t.Start()
    family.Name = name
    t.Commit()
    return family
