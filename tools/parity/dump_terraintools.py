#! python3
# -*- coding: utf-8 -*-
"""Golden dump for TerrainTools (PadGrader, WayGrader, CutFillReport engine) on tests/fixtures/terrain.3dm.

Run inside Rhino 8:  _-RunPythonScript "<repo>/tools/parity/dump_terraintools.py"
Writes tests/golden/terraintools.json (compact). The document's content is replaced by the fixture.

Covers TerrainTools/_core: terrain (coercion, project_z, grid bounds, unit label), grading
(grade_pads in every elevation mode, grade_corridor crown/single), volumes (cut_fill,
per_station), meshbuild (grid_to_mesh counts), and CutFillReport.grade_from_two.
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

from TerrainTools._core import terrain as T, grading as Gr, volumes as V, meshbuild as M
for _m in (T, Gr, V, M):
    _il.reload(_m)

FIXTURE = "terrain.3dm"
NS = uuid.UUID("6f1d2b1e-4c0a-4b8e-9a51-2d7c1e0f9a00")


def gid(name):
    import System
    return System.Guid(str(uuid.uuid5(NS, "terrain:" + name)))


doc = G.load_fixture(FIXTURE)
CFR = G.load_tool("TerrainTools/CutFillReport/CutFillReport.py", "CutFillReport")

CELL = 2.0
M_CUT = 0.5    # 2:1
M_FILL = 0.5
REACH = 12.0


def curve(name):
    return rs.coercecurve(gid(name))


def grade_dict(g):
    return {
        "kind": g.kind, "x0": g.x0, "y0": g.y0, "cell": g.cell, "nx": g.nx, "ny": g.ny,
        "z_design": g.z_design, "z_terrain": g.z_terrain,
        "region_mask": [[1 if b else 0 for b in row] for row in g.region_mask],
        "flags": g.flags, "stations": g.stations, "station_spacing": g.station_spacing,
        "cut_fill": V.cut_fill(g), "per_station": V.per_station(g),
    }


def mesh_counts(g):
    m = M.grid_to_mesh(g)
    return {"vertices": m.Vertices.Count, "faces": m.Faces.Count} if m else None


cases = {}
terr_mesh = T.TerrainModel(gid("mesh"))
terr_srf = T.TerrainModel(gid("surface"))
terr_mod = T.TerrainModel(gid("modified"))

G.run_safely(cases, "unit_label", T.model_unit_label)
G.run_safely(cases, "obj_type_label", lambda: {n: T.obj_type_label(gid(n)) for n in ("mesh", "surface", "pad_rect")})
G.run_safely(cases, "terrain_mesh_info", lambda: {
    n: {"vertices": t.mesh.Vertices.Count, "faces": t.mesh.Faces.Count,
        "bbox": [t.bbox.Min, t.bbox.Max]} for n, t in (("mesh", terr_mesh), ("surface", terr_srf))})

SAMPLE_XY = [(x, y) for x in (-5.0, 0.0, 3.3, 17.25, 40.0, 61.7, 79.99, 80.0, 85.0) for y in (-2.0, 0.0, 12.5, 30.0, 47.1, 60.0, 64.0)]
G.run_safely(cases, "project_z|mesh", lambda: [[x, y, terr_mesh.project_z(x, y)] for x, y in SAMPLE_XY])
G.run_safely(cases, "project_z|surface", lambda: [[x, y, terr_srf.project_z(x, y)] for x, y in SAMPLE_XY])
G.run_safely(cases, "sample_grid|mesh", lambda: terr_mesh.sample_grid(10.0, 10.0, 5, 4, 7.5))
G.run_safely(cases, "make_grid_bounds", lambda: {
    "pad_rect": list(T.make_grid_bounds(curve("pad_rect"), REACH, CELL)),
    "cl_s": list(T.make_grid_bounds(curve("cl_s"), 2.0 + 15.0, CELL)),
    "points": list(T.make_grid_bounds([rg.Point3d(1, 2, 3), rg.Point3d(4, 9, 0)], 0.0, 0.7)),
})
G.run_safely(cases, "design_z", lambda: [[zt, ze, d, mc, mf, Gr.design_z(zt, ze, d, mc, mf)] for zt, ze, d, mc, mf in [
    (10, 5, 2, 0.5, 0.5), (10, 5, 20, 0.5, 0.5), (2, 5, 1, 0.5, 0.5), (2, 5, 10, 0.5, 0.5),
    (5, 5, 3, 0.5, 0.5), (10, 5, 2, 0.0, 0.5), (2, 5, 2, 0.5, 0.0), (5.0000000001, 5, 1, 1, 1)]])

PAD_CASES = [
    ("pads|rect|mean|mesh", terr_mesh, ["pad_rect"], "mean"),
    ("pads|rect|min|mesh", terr_mesh, ["pad_rect"], "min"),
    ("pads|rect|max|mesh", terr_mesh, ["pad_rect"], "max"),
    ("pads|rect|6.0|mesh", terr_mesh, ["pad_rect"], 6.0),
    ("pads|both|mean|mesh", terr_mesh, ["pad_rect", "pad_l"], "mean"),
    ("pads|l|mean|surface", terr_srf, ["pad_l"], "mean"),
]
for name, terr, pads, mode in PAD_CASES:
    def run(terr=terr, pads=pads, mode=mode):
        g = Gr.grade_pads(terr, [curve(p) for p in pads], mode, M_CUT, M_FILL, CELL, REACH)
        d = grade_dict(g)
        d["pad_elevation"] = [Gr._pad_elevation(terr, curve(p), mode, CELL)[0] for p in pads]
        d["mesh"] = mesh_counts(g)
        return d
    G.run_safely(cases, name, run)

WAY_CASES = [
    ("way|cl_s|crown", "cl_s", "crown"),
    ("way|cl_s|single", "cl_s", "single"),
    ("way|cl_tight|crown", "cl_tight", "crown"),
    ("way|cl_loop|crown", "cl_loop", "crown"),
]
for name, cl, fall in WAY_CASES:
    def run(cl=cl, fall=fall):
        p = Gr.WayParams(width=4.0, m_cross=0.02, crossfall=fall, m_cut=M_CUT, m_fill=M_FILL, cell=CELL, station=None, max_reach=8.0)
        g = Gr.grade_corridor(terr_mesh, curve(cl), p)
        d = grade_dict(g)
        d["mesh"] = mesh_counts(g)
        return d
    G.run_safely(cases, name, run)

G.run_safely(cases, "compare|boundary", lambda: grade_dict(CFR.grade_from_two(terr_mesh, terr_mod, CELL, curve("boundary"))))
G.run_safely(cases, "compare|overlap", lambda: grade_dict(CFR.grade_from_two(terr_mesh, terr_mod, 4.0, None)))

G.write_golden("terraintools", FIXTURE, cases, "TerrainTools/_core + CutFillReport.grade_from_two", compact=True, notes=[
    "Slopes: m_cut = m_fill = 0.5 (2:1), cell 2.0, pad reach cap 12, way width 4 crossfall 0.02 reach 8.",
    "Grids are [j][i] like GradeResult; region_mask as 0/1. Mesh vertex Z: compare at model tolerance (PLAN.md).",
    "The surface terrain is meshed with MeshingParameters.Default, as terrain.coerce_to_mesh does.",
])
doc.Modified = False
