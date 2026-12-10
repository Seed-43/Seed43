# -*- coding: utf-8 -*-
"""The Rebar tool's shared parameters: how it recognises what it made and what it applied.

"S43 Key" (on what the tool creates): see below. "S43 Rebar Settings" (on the host elements): the settings
JSON the tool last applied to that element, so an Update button can rebuild it without the settings window.

Every bar, duct and extra the tool creates carries a key, "<host id>|<group>|<index>", in this instance
parameter, so a re-apply can match old elements to new ones and update them in place instead of deleting and
recreating them. The usual parameters (Comments, Mark, Partition) stay free for users.

The parameter has a fixed GUID, so it is the same in every project. It is bound once, on first use, to
Rebar, Structural Columns, Structural Framing and Generic Models, from a small definition file kept in
the user's pyRevit data folder.
"""
import os
import System
from Autodesk.Revit import DB

__all__ = ["NAME", "SETTINGS", "ensure", "get", "set_key", "make_key", "save_settings", "load_settings"]

# ── CONSTANTS ───────────────────────────────────────────────────────────────

NAME = u"S43 Key"
SETTINGS = u"S43 Rebar Settings"
GUID = System.Guid("6f1d3b52-8a47-4c0e-9b6a-43d5e2c7a143")
GUID_SETTINGS = System.Guid("6f1d3b52-8a47-4c0e-9b6a-43d5e2c7a144")
GROUP = u"Seed43"
B = DB.BuiltInCategory
# (name, guid, categories it binds to)
PARAMS = (
    (NAME, GUID, (B.OST_Rebar, B.OST_StructuralColumns, B.OST_StructuralFraming, B.OST_GenericModel)),
    (SETTINGS, GUID_SETTINGS, (B.OST_Walls, B.OST_Floors, B.OST_StructuralColumns, B.OST_StructuralFraming,
                               B.OST_StructuralFoundation, B.OST_Stairs)),
)


# ── HELPERS (private to this file) ──────────────────────────────────────────

def _bound(doc, name):
    it = doc.ParameterBindings.ForwardIterator()
    while it.MoveNext():
        if it.Key.Name == name:
            return it.Key
    return None


def _definition_file(app):
    """A definition file holding the parameters with their fixed GUIDs, in the user's data folder."""
    folder = os.path.join(os.environ.get("APPDATA", ""), "pyRevit", "Seed43")
    if not os.path.isdir(folder):
        os.makedirs(folder)
    path = os.path.join(folder, "Seed43_Rebar_SharedParameters.txt")
    nl = "\r\n"
    text = nl.join(["# This is a Shared Parameters file for the Seed43 Rebar tool.",
                    "*META\tVERSION\tMINVERSION", "META\t2\t1", "*GROUP\tID\tNAME", "GROUP\t1\t" + GROUP,
                    "*PARAM\tGUID\tNAME\tDATATYPE\tDATACATEGORY\tGROUP\tVISIBLE\tDESCRIPTION\tUSERMODIFIABLE\tHIDEWHENNOVALUE"]) + nl
    for name, guid, _ in PARAMS:
        text += "PARAM\t%s\t%s\tTEXT\t\t1\t1\tSeed43 Rebar tool, do not edit\t0\t0" % (str(guid), name) + nl
    same = False
    if os.path.isfile(path):
        with open(path, "rb") as f:
            same = f.read() == text
    if not same:
        with open(path, "wb") as f:
            f.write(text)
    return path


# ── API ─────────────────────────────────────────────────────────────────────

def ensure(doc):
    """Bind the Seed43 rebar parameters in the project when missing. Opens its own transaction: call outside
    others. Returns True when all are bound."""
    todo = [p for p in PARAMS if _bound(doc, p[0]) is None]
    if not todo:
        return True
    app = doc.Application
    old = app.SharedParametersFilename
    app.SharedParametersFilename = _definition_file(app)
    t = DB.Transaction(doc, u"Seed43 rebar parameters")
    try:
        t.Start()
        dfile = app.OpenSharedParameterFile()
        defs = {}
        for grp in dfile.Groups:
            for d in grp.Definitions:
                defs[d.Name] = d
        ok = True
        for name, _, cats_in in todo:
            cats = app.Create.NewCategorySet()
            for bic in cats_in:
                cats.Insert(DB.Category.GetCategory(doc, bic))
            ok = bool(doc.ParameterBindings.Insert(defs[name], app.Create.NewInstanceBinding(cats), DB.GroupTypeId.Data)) and ok
        t.Commit()
        return ok
    except Exception:
        if t.GetStatus() == DB.TransactionStatus.Started:
            t.RollBack()
        raise
    finally:
        app.SharedParametersFilename = old


def make_key(host, group, index):
    return u"%s|%s|%s" % (host.Id.ToString(), group, index)


def set_key(element, key):
    """Write the key; needs an open transaction. False when the parameter is not on the element."""
    p = element.get_Parameter(GUID)
    if p is None or p.IsReadOnly:
        return False
    p.Set(key)
    return True


def get(element):
    """The element's key text, or u''."""
    p = element.get_Parameter(GUID)
    return (p.AsString() or u"") if p is not None else u""


def _uni(v):
    """Settings with every byte str turned into unicode (IronPython has no cp1252 decoder for json)."""
    if isinstance(v, dict):
        return dict((_uni(a), _uni(b)) for a, b in v.items())
    if isinstance(v, (list, tuple)):
        return [_uni(a) for a in v]
    if isinstance(v, str):
        return u"".join(unichr(ord(c)) for c in v)
    return v


def save_settings(host, st):
    """Store the settings (a dict) on the host as JSON; needs an open transaction. False when the host's
    category does not carry the parameter."""
    import json
    p = host.get_Parameter(GUID_SETTINGS)
    if p is None or p.IsReadOnly:
        return False
    p.Set(json.dumps(_uni(st), ensure_ascii=False))
    return True


def load_settings(host):
    """The settings last applied to the host, or None."""
    import json
    p = host.get_Parameter(GUID_SETTINGS)
    txt = p.AsString() if p is not None else None
    if not txt:
        return None
    try:
        return json.loads(txt)
    except ValueError:
        return None
