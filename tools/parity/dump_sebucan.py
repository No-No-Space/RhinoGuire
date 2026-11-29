#! python3
# -*- coding: utf-8 -*-
"""Golden dump for Sebucan (MeshTools/WrapeMeshOnMesh/Sebucan.py) on tests/fixtures/terrain.3dm.

Run inside Rhino 8:  _-RunPythonScript "<repo>/tools/parity/dump_sebucan.py"
Writes tests/golden/sebucan.json (compact). The document's content is replaced by the fixture.
"""

import os
import sys
import uuid

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import _golden as G
import importlib as _il; _il.reload(G)  # Rhino keeps modules loaded between runs

FIXTURE = "terrain.3dm"
NS = uuid.UUID("6f1d2b1e-4c0a-4b8e-9a51-2d7c1e0f9a00")


def gid(name):
    import System
    return System.Guid(str(uuid.uuid5(NS, "terrain:" + name)))


doc = G.load_fixture(FIXTURE)
S = G.load_tool("MeshTools/WrapeMeshOnMesh/Sebucan.py", "Sebucan")


def mesh_dict(m, hit, miss):
    return {
        "hit": hit, "miss": miss,
        "vertex_count": m.Vertices.Count, "face_count": m.Faces.Count,
        "vertices": [[float(v.X), float(v.Y), float(v.Z)] for v in m.Vertices],
        "faces": [[f.A, f.B, f.C, f.D] for f in m.Faces],
    }


cases = {}
src = S.coerce_to_mesh(gid("sebucan_src"))
dest = {"mesh": S.coerce_to_mesh(gid("mesh")), "surface": S.coerce_to_mesh(gid("surface"))}

G.run_safely(cases, "type_labels", lambda: {n: S._obj_type_label(gid(n)) for n in ("mesh", "surface", "sebucan_src", "pad_rect")})
G.run_safely(cases, "coerce", lambda: {n: {"vertices": m.Vertices.Count, "faces": m.Faces.Count} for n, m in dest.items()})
for dname, dmesh in dest.items():
    G.run_safely(cases, "wrap|" + dname, lambda dmesh=dmesh: mesh_dict(*S.wrap_mesh_on_mesh(src, dmesh)))
    for tol, iters in ((0.25, 2), (0.05, 3)):
        G.run_safely(cases, "adaptive|%s|tol%s|it%d" % (dname, tol, iters),
                     lambda dmesh=dmesh, tol=tol, iters=iters: mesh_dict(*S.adaptive_wrap_mesh(src, dmesh, tol, iters)))

G.write_golden("sebucan", FIXTURE, cases, "MeshTools/WrapeMeshOnMesh/Sebucan.py", compact=True, notes=[
    "Source: an 8 x 6 flat quad mesh at z 20, partly outside the terrain (misses keep their Z).",
    "Vertex order follows the Python lists; Compact() may renumber, so compare after the same Compact().",
])
doc.Modified = False
