#! python3
# -*- coding: utf-8 -*-
"""Golden dump for Trocha (RoadTool/_core/geometry.py build_slab) on tests/fixtures/terrain.3dm.

Run inside Rhino 8:  _-RunPythonScript "<repo>/tools/parity/dump_trocha.py"
Writes tests/golden/trocha.json. The document's content is replaced by the fixture.

Dumps build_slab metrics (not the Brep itself): ok, flags, top_rise, thickness, solid
volume/area/bounding box, face count; plus the pipeline steps that feed them.
"""

import os
import sys
import uuid

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import _golden as G
import importlib as _il; _il.reload(G)  # Rhino keeps modules loaded between runs

import Rhino.Geometry as rg
import rhinoscriptsyntax as rs
import scriptcontext as sc

from TerrainTools._core import terrain as T
from RoadTool._core import config as CFG, geometry as GEO
for _m in (T, CFG, GEO):
    _il.reload(_m)

FIXTURE = "terrain.3dm"
NS = uuid.UUID("6f1d2b1e-4c0a-4b8e-9a51-2d7c1e0f9a00")


def gid(name):
    import System
    return System.Guid(str(uuid.uuid5(NS, "terrain:" + name)))


doc = G.load_fixture(FIXTURE)
terr = T.TerrainModel(gid("mesh"))
TOL = sc.doc.ModelAbsoluteTolerance


def slab_dict(res):
    out = {"ok": res.ok, "flags": res.flags, "top_rise": res.top_rise, "thickness": res.thickness}
    b = res.brep
    if b is not None:
        vmp = rg.VolumeMassProperties.Compute(b) if b.IsSolid else None
        bb = b.GetBoundingBox(True)
        out.update({
            "is_solid": b.IsSolid, "faces": b.Faces.Count, "edges": b.Edges.Count,
            "area": b.GetArea(), "volume": vmp.Volume if vmp else None,
            "bbox": [bb.Min, bb.Max],
        })
    return out


cases = {}
G.run_safely(cases, "config_defaults", lambda: {k: v for k, v in vars(CFG.TrochaConfig(TOL)).items()})
G.run_safely(cases, "resolved_max_drift", lambda: [CFG.TrochaConfig(TOL).resolved_max_drift(w) for w in (0.001, 4.0, 10.0)])

for cl in ("cl_s", "cl_tight", "cl_loop"):
    crv = rs.coercecurve(gid(cl))
    G.run_safely(cases, "problems|" + cl, lambda crv=crv: GEO._centerline_problems(crv, 4.0))
    G.run_safely(cases, "stations|" + cl, lambda crv=crv: [len(GEO._stations(crv, 2.0)[0])])
    for width, thick, smooth in ((4.0, 0.25, True), (4.0, 0.25, False), (6.0, 0.4, True)):
        name = "slab|%s|w%s|t%s|%s" % (cl, width, thick, "smooth" if smooth else "raw")
        G.run_safely(cases, name, lambda crv=crv, width=width, thick=thick, smooth=smooth:
                     slab_dict(GEO.build_slab(crv, terr, width, thick, CFG.TrochaConfig(TOL, smooth_center=smooth))))

G.write_golden("trocha", FIXTURE, cases, "RoadTool/_core/geometry.py build_slab", notes=[
    "Terrain: the fixture mesh. TrochaConfig(tolerance=document tolerance 0.001) with defaults unless named.",
    "Volume and area of the slab: compare 1e-6 relative only if the C# pipeline reproduces the same Breps; "
    "otherwise WP-2G should agree a looser tolerance with Aksel.",
    "State (RG_ROAD_* user strings, layers, undo) is document logic and is checked by WP-2G's smoke test, not here.",
])
doc.Modified = False
