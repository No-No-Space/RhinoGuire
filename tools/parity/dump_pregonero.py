#! python3
# -*- coding: utf-8 -*-
"""Golden dump for Pregonero (Tagging/Pregonero.py) on tests/fixtures/userdata.3dm.

Run inside Rhino 8:  _-RunPythonScript "<repo>/tools/parity/dump_pregonero.py"
Writes tests/golden/pregonero.json. The document's content is replaced by the fixture;
leaders and texts are added to it (the fixture file is not touched).
"""

import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import _golden as G
import importlib as _il; _il.reload(G)  # Rhino keeps modules loaded between runs

import Rhino
import Rhino.Geometry as rg
import rhinoscriptsyntax as rs
import scriptcontext as sc

FIXTURE = "userdata.3dm"
doc = G.load_fixture(FIXTURE)
P = G.load_tool("Tagging/Pregonero.py", "Pregonero")

TEMPLATES = [
    "{Name}",
    "{Type}: {Name}\n{Floor}",
    "{ Name } / {Name} / {Zone}",
    "No placeholders",
    "{Status}{Missing Key}",
    "{a{b}c} {} {  }",
    "",
]

cases = {}
G.run_safely(cases, "parse_template_keys", lambda: {t: P.parse_template_keys(t) for t in TEMPLATES})

object_ids = [o.Id for o in doc.Objects]
G.run_safely(cases, "object_user_text", lambda: {str(g): [[k, v] for k, v in P.get_object_user_text(g).items()] for g in object_ids})
G.run_safely(cases, "build_leader_text", lambda: {str(g): P.build_leader_text("{Type}: {Name}\n{Floor}", g) for g in object_ids})
G.run_safely(cases, "bbox_center", lambda: {str(g): P._bbox_center(g) for g in object_ids})

# ensure_keys mutates the objects: record what was created, then what the objects hold.
TEMPLATE = "{Type} {Name} {Status}"


def run_ensure():
    keys = P.parse_template_keys(TEMPLATE)
    created = {str(g): P.ensure_keys(g, keys) for g in object_ids}
    after = {str(g): sorted(rs.GetUserText(g) or []) for g in object_ids}
    values = {str(g): {k: rs.GetUserText(g, k) for k in keys} for g in object_ids}
    return {"template": TEMPLATE, "created": created, "keys_after": after, "values": values}


G.run_safely(cases, "ensure_keys", run_ensure)


def describe_annotation(gid):
    obj = sc.doc.Objects.FindId(gid)
    if obj is None:
        return None
    geo = obj.Geometry
    out = {"type": type(geo).__name__,
           "text_with_fields": geo.PlainTextWithFields if hasattr(geo, "PlainTextWithFields") else None,
           "plain_text": geo.PlainText if hasattr(geo, "PlainText") else None,
           "text_height": geo.TextHeight if hasattr(geo, "TextHeight") else None}
    if isinstance(geo, rg.Leader):
        out["points"] = [p for p in geo.Points3D]
    if isinstance(geo, rg.TextEntity):
        out["plane_origin"] = geo.Plane.Origin
    return out


def run_place():
    # place_leader / place_text build their plane from the active viewport's CPlane: use Top (World XY).
    sc.doc.Views.ActiveView.ActiveViewport.SetConstructionPlane(rg.Plane.WorldXY)
    style = sc.doc.DimStyles.Current
    res = {}
    for g in object_ids[:4]:
        tip = P._bbox_center(g)
        text_pt = rg.Point3d(tip.X + 2.0, tip.Y + 1.5, tip.Z)
        lid = P.place_leader("{Name} ({Type})", g, tip, text_pt, style.Id, 0.4, True)
        tid = P.place_text("{Name}", g, rg.Point3d(tip.X, tip.Y - 2.0, tip.Z), style.Id, 0.3)
        res[str(g)] = {"leader": describe_annotation(lid) if lid else None, "text": describe_annotation(tid) if tid else None}
    return res


G.run_safely(cases, "place", run_place)

G.write_golden("pregonero", FIXTURE, cases, "Tagging/Pregonero.py", notes=[
    "The interactive two-click loop (run_tagging) needs viewport picks and is not dumped; place_leader/place_text "
    "are called directly with the bounding-box centre as arrow point.",
    "ensure_keys runs after the read-only cases, so object_user_text shows the fixture's original user text.",
])
doc.Modified = False
