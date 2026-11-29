#! python3
# -*- coding: utf-8 -*-
"""Build the synthetic parity fixtures in tests/fixtures/ (WP-1C).

Run inside Rhino 8:   _-RunPythonScript "<repo>/tools/parity/build_fixtures.py"

Every fixture is written with Rhino.FileIO.File3dm (no document state involved) and
every object gets a deterministic id (uuid5 of a readable name), so rebuilding the
fixtures reproduces the same ids and the goldens stay valid.

Fixtures
  lindero_stack.3dm  Parent::Level::Category layer tree with stacked boxes, known
                     overlaps (same category, cross-category, Z-banded), a courtyard
                     solid (hole), a closed curve, a hatch, objects directly on a level
                     and on the parent, a text on Building::_TEXT and an ignored
                     sub-layer. User text "Raum" and "Nutzung" on most objects.
  userdata.3dm       Objects with varied user text (missing keys, empty values, case,
                     unicode) for Baquiano, Pregonero, Arriero and Chivito.
  terrain.3dm        Rolling terrain as a mesh and as a trimmed surface, a second
                     (modified) terrain mesh, pad curves, centerlines (gentle S, tight
                     corner, closed loop) and a flat source mesh for Sebucan.
"""

import math
import os
import uuid

import Rhino
import Rhino.Geometry as rg
from Rhino.FileIO import File3dm
from Rhino.DocObjects import Layer, ObjectAttributes, ObjectColorSource
import System

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.normpath(os.path.join(HERE, "..", ".."))
OUT = os.path.join(ROOT, "tests", "fixtures")

NS = uuid.UUID("6f1d2b1e-4c0a-4b8e-9a51-2d7c1e0f9a00")


def gid(name):
    """Deterministic object id for a readable name."""
    return System.Guid(str(uuid.uuid5(NS, name)))


class Builder(object):
    def __init__(self, units=Rhino.UnitSystem.Meters, tol=0.001):
        self.f = File3dm()
        self.f.Settings.ModelUnitSystem = units
        self.f.Settings.ModelAbsoluteTolerance = tol
        self.layers = {}

    def layer(self, full_path):
        if full_path in self.layers:
            return self.layers[full_path]
        parts = full_path.split("::")
        parent_id = System.Guid.Empty
        if len(parts) > 1:
            parent_idx = self.layer("::".join(parts[:-1]))
            parent_id = self.f.AllLayers.FindIndex(parent_idx).Id
        lay = Layer()
        lay.Name = parts[-1]
        lay.Id = gid("layer:" + full_path)
        lay.ParentLayerId = parent_id
        self.f.AllLayers.Add(lay)
        idx = len(self.layers)  # File3dm layer index = insertion order
        self.layers[full_path] = idx
        return idx

    def attrs(self, name, layer, user=None, obj_name=None):
        a = ObjectAttributes()
        a.ObjectId = gid(name)
        a.LayerIndex = self.layer(layer)
        if obj_name:
            a.Name = obj_name
        for k, v in (user or []):
            a.SetUserString(k, v)
        return a

    def save(self, file_name):
        if not os.path.isdir(OUT):
            os.makedirs(OUT)
        path = os.path.join(OUT, file_name)
        ok = self.f.Write(path, 8)
        print("%s %s (%d objects, %d layers)" % ("wrote" if ok else "FAILED", path, self.f.Objects.Count, self.f.AllLayers.Count))
        return ok


def box(x0, y0, z0, x1, y1, z1):
    return rg.Box(rg.BoundingBox(rg.Point3d(x0, y0, z0), rg.Point3d(x1, y1, z1))).ToBrep()


def rect(x0, y0, x1, y1, z=0.0):
    pts = [rg.Point3d(x0, y0, z), rg.Point3d(x1, y0, z), rg.Point3d(x1, y1, z), rg.Point3d(x0, y1, z), rg.Point3d(x0, y0, z)]
    return rg.PolylineCurve(pts)


# ---------------------------------------------------------------------------
# lindero_stack.3dm
# ---------------------------------------------------------------------------

def build_lindero():
    b = Builder()
    P = "Building"
    EG = P + "::EG 00"
    OG1 = P + "::OG 01"
    OG2 = P + "::OG 02"
    for lp in (P, EG, EG + "::NUF 1", EG + "::VF", EG + "::_Hilfslinien", OG1, OG1 + "::NUF 1", OG1 + "::TF",
               OG1 + "::Wohnen::NUF 2", OG2, OG2 + "::NUF 1", P + "::_TEXT", "Context"):
        b.layer(lp)

    def add_box(name, layer, bx, raum=None, nutzung=None, obj_name=None):
        user = []
        if raum is not None:
            user.append(("Raum", raum))
        if nutzung is not None:
            user.append(("Nutzung", nutzung))
        b.f.Objects.AddBrep(bx, b.attrs("lindero:" + name, layer, user, obj_name))

    # EG 00 (z 0..3): two overlapping NUF boxes (overlap 2 x 10 = 20), a VF box overlapping NUF (cross-category 10).
    add_box("eg_nuf_a", EG + "::NUF 1", box(0, 0, 0, 10, 10, 3), "Büro 1", "Office")
    add_box("eg_nuf_b", EG + "::NUF 1", box(8, 0, 0, 18, 10, 3), "Büro 2", "Office")
    add_box("eg_vf_a", EG + "::VF", box(15, 5, 0, 25, 10, 3), "Flur", "Circulation")
    # Courtyard solid: 20 x 20 ring with a 6 x 6 hole -> 400 - 36 = 364.
    outer = box(0, 20, 0, 20, 40, 3)
    inner = box(7, 27, -1, 13, 33, 4)
    ring = rg.Brep.CreateBooleanDifference(outer, inner, 0.001)
    add_box("eg_nuf_ring", EG + "::NUF 1", ring[0], "Hof", "Office")
    # Closed planar curve (footprint 5 x 4 = 20) and a hatch (3 x 3 = 9) on VF.
    b.f.Objects.AddCurve(rect(30, 0, 35, 4), b.attrs("lindero:eg_vf_curve", EG + "::VF", [("Raum", "Treppe"), ("Nutzung", "Circulation")]))
    hatches = rg.Hatch.Create(rect(30, 10, 33, 13), 0, 0.0, 1.0, 0.001)
    if hatches:
        b.f.Objects.AddHatch(hatches[0], b.attrs("lindero:eg_vf_hatch", EG + "::VF", [("Raum", "Schacht")]))
    # Ignored sub-layer content (must not be measured).
    add_box("eg_ignored", EG + "::_Hilfslinien", box(0, 0, 0, 50, 50, 1), "IGNORED", "Ignored")

    # OG 01 (z 3..6): NUF box + a second NUF box in the same Z band (z 3.2) overlapping 5 x 10 = 50.
    add_box("og1_nuf_a", OG1 + "::NUF 1", box(0, 0, 3, 10, 10, 6), "Büro 3", "Office")
    add_box("og1_nuf_b", OG1 + "::NUF 1", box(5, 0, 3.2, 15, 10, 6.2), "Büro 4", "Office", obj_name="Named box")
    # A box stacked well above in the same category (z 9): separate band, summed not merged.
    add_box("og1_nuf_high", OG1 + "::NUF 1", box(0, 0, 9, 10, 10, 10), "Galerie", "Office")
    add_box("og1_tf", OG1 + "::TF", box(20, 0, 3, 26, 6, 6), "Technik", None)
    add_box("og1_deep", OG1 + "::Wohnen::NUF 2", box(30, 0, 3, 38, 8, 6), "Wohnen 1", "Living")
    # Directly on the level layer (category placeholder).
    add_box("og1_direct", OG1, box(40, 0, 3, 44, 4, 6), "Lager", "Storage")

    # OG 02 (z 6..9): one box without user text (label falls back to the short id).
    add_box("og2_nuf", OG2 + "::NUF 1", box(0, 0, 6, 12, 10, 9))

    # Directly on the parent (not measured, warned) and outside the parent.
    add_box("parent_direct", P, box(60, 0, 0, 62, 2, 3), "Parent", "Office")
    add_box("context", "Context", box(-20, -20, 0, -10, -10, 3), "Nachbar", "Office")

    # Text on the _TEXT layer (unmeasurable, ignored subtree).
    b.f.Objects.AddText("Lindero fixture", rg.Plane.WorldXY, 1.0, "Arial", False, False,
                        b.attrs("lindero:text", P + "::_TEXT"))
    b.save("lindero_stack.3dm")


# ---------------------------------------------------------------------------
# userdata.3dm
# ---------------------------------------------------------------------------

USERDATA = [
    # name, layer, geometry kind, [(key, value)]
    ("door_01", "Doors", "box", [("Type", "Door"), ("Name", "D-01"), ("Floor", "EG"), ("Status", "Approved"), ("Zone", "North")]),
    ("door_02", "Doors", "box", [("Type", "door"), ("Name", "D-02"), ("Floor", "OG1"), ("Status", "approved"), ("Zone", "South")]),
    ("door_03", "Doors", "box", [("Type", "Door"), ("Name", "D-03 fire"), ("Floor", "EG"), ("Status", ""), ("Zone", "North")]),
    ("window_01", "Windows", "box", [("Type", "Window"), ("Name", "W-01"), ("Floor", "EG"), ("Status", "Pending")]),
    ("window_02", "Windows", "box", [("Type", "Window"), ("Name", "W-02"), ("Floor", "OG1"), ("Status", "Rejected"), ("Zone", "south")]),
    ("wall_01", "Walls", "box", [("Type", "Wall"), ("Name", "Außenwand"), ("Floor", "EG"), ("Material", "Beton C30/37")]),
    ("wall_02", "Walls", "box", [("Type", "Wall"), ("Name", "Innenwand"), ("Floor", "OG1"), ("Material", "Mauerwerk")]),
    ("room_01", "Rooms", "curve", [("Type", "Room"), ("Name", "Büro"), ("Area", "24.5"), ("Zone", "North")]),
    ("room_02", "Rooms", "curve", [("Type", "Room"), ("Name", "Küche"), ("Area", "12"), ("Zone", "")]),
    ("point_01", "Points", "point", [("Name", "Survey A"), ("Elevation", "101.25")]),
    ("point_02", "Points", "point", [("name", "lowercase key"), ("Elevation", "99.9")]),
    ("bare_box", "Default", "box", []),
    ("only_type", "Default", "box", [("Type", "Furniture")]),
    ("spaces", "Default", "box", [("Type", "  Padded  "), ("Name", "Leading and trailing")]),
]


def build_userdata():
    b = Builder()
    for i, (name, layer, kind, user) in enumerate(USERDATA):
        a = b.attrs("userdata:" + name, layer, user, obj_name=name)
        x = (i % 5) * 4.0
        y = (i // 5) * 4.0
        if kind == "box":
            b.f.Objects.AddBrep(box(x, y, 0, x + 2, y + 2, 2), a)
        elif kind == "curve":
            b.f.Objects.AddCurve(rect(x, y, x + 3, y + 3), a)
        else:
            b.f.Objects.AddPoint(rg.Point3d(x, y, 0), a)
    b.save("userdata.3dm")


# ---------------------------------------------------------------------------
# terrain.3dm
# ---------------------------------------------------------------------------

def terrain_z(x, y):
    return 5.0 + 3.0 * math.sin(x / 12.0) + 2.0 * math.cos(y / 9.0) + 0.02 * x


def modified_z(x, y):
    """A 'modified' terrain for CutFillReport's two-terrain mode: a flat platform plus a mound."""
    z = terrain_z(x, y)
    if 20 <= x <= 40 and 15 <= y <= 35:
        z = 6.0
    d = math.hypot(x - 60, y - 40)
    if d < 10:
        z += 2.0 * (1 - d / 10.0)
    return z


def grid_mesh(fn, x0, y0, x1, y1, nx, ny):
    m = rg.Mesh()
    for j in range(ny + 1):
        y = y0 + (y1 - y0) * j / float(ny)
        for i in range(nx + 1):
            x = x0 + (x1 - x0) * i / float(nx)
            m.Vertices.Add(x, y, fn(x, y))
    for j in range(ny):
        for i in range(nx):
            a = j * (nx + 1) + i
            m.Faces.AddFace(a, a + 1, a + nx + 2, a + nx + 1)
    m.Normals.ComputeNormals()
    m.Compact()
    return m


def build_terrain():
    b = Builder()
    X0, Y0, X1, Y1 = 0.0, 0.0, 80.0, 60.0
    b.f.Objects.AddMesh(grid_mesh(terrain_z, X0, Y0, X1, Y1, 40, 30), b.attrs("terrain:mesh", "Terrain::Mesh"))
    b.f.Objects.AddMesh(grid_mesh(modified_z, X0, Y0, X1, Y1, 40, 30), b.attrs("terrain:modified", "Terrain::Modified"))

    # The same terrain as a NURBS surface through a 21 x 16 point grid, trimmed by a rounded boundary.
    pts = []
    nu, nv = 21, 16
    for i in range(nu):
        x = X0 + (X1 - X0) * i / float(nu - 1)
        for j in range(nv):
            y = Y0 + (Y1 - Y0) * j / float(nv - 1)
            pts.append(rg.Point3d(x, y, terrain_z(x, y)))
    srf = rg.NurbsSurface.CreateThroughPoints(pts, nu, nv, 3, 3, False, False)
    brep = srf.ToBrep()
    trim = rg.Curve.CreateInterpolatedCurve([rg.Point3d(4, 4, 0), rg.Point3d(76, 3, 0), rg.Point3d(77, 56, 0),
                                             rg.Point3d(40, 58, 0), rg.Point3d(3, 55, 0), rg.Point3d(4, 4, 0)], 3,
                                            rg.CurveKnotStyle.ChordPeriodic)
    split = brep.Faces[0].Split([trim.Rebuild(40, 3, True) or trim], 0.001) if trim else None
    trimmed = None
    if split:
        # Keep the face whose area centre lies inside the trim curve.
        for fi in range(split.Faces.Count):
            fb = split.Faces[fi].DuplicateFace(False)
            amp = rg.AreaMassProperties.Compute(fb)
            c = amp.Centroid if amp else None
            if c and trim.Contains(rg.Point3d(c.X, c.Y, 0), rg.Plane.WorldXY, 0.001) == rg.PointContainment.Inside:
                trimmed = fb
                break
    b.f.Objects.AddBrep(trimmed or brep, b.attrs("terrain:surface", "Terrain::Surface"))

    # Pads: a rectangle and an L-shape (closed planar curves at z 0).
    b.f.Objects.AddCurve(rect(22, 18, 36, 30), b.attrs("terrain:pad_rect", "Pads"))
    lshape = rg.PolylineCurve([rg.Point3d(50, 10, 0), rg.Point3d(64, 10, 0), rg.Point3d(64, 16, 0), rg.Point3d(56, 16, 0),
                               rg.Point3d(56, 24, 0), rg.Point3d(50, 24, 0), rg.Point3d(50, 10, 0)])
    b.f.Objects.AddCurve(lshape, b.attrs("terrain:pad_l", "Pads"))
    # CutFillReport boundary.
    b.f.Objects.AddCurve(rect(15, 10, 70, 50), b.attrs("terrain:boundary", "Boundary"))

    # Centerlines.
    s_curve = rg.Curve.CreateInterpolatedCurve([rg.Point3d(8, 8, 0), rg.Point3d(25, 15, 0), rg.Point3d(40, 10, 0),
                                                rg.Point3d(55, 25, 0), rg.Point3d(70, 30, 0)], 3)
    b.f.Objects.AddCurve(s_curve, b.attrs("terrain:cl_s", "Centerlines"))
    tight = rg.PolylineCurve([rg.Point3d(10, 50, 0), rg.Point3d(30, 50, 0), rg.Point3d(31, 40, 0), rg.Point3d(45, 42, 0)])
    b.f.Objects.AddCurve(tight, b.attrs("terrain:cl_tight", "Centerlines"))
    loop = rg.ArcCurve(rg.Circle(rg.Plane(rg.Point3d(60, 42, 0), rg.Vector3d.ZAxis), 9.0))
    b.f.Objects.AddCurve(loop, b.attrs("terrain:cl_loop", "Centerlines"))

    # Sebucan source: a coarse flat mesh (8 x 6 quads) above part of the terrain, partly outside it.
    b.f.Objects.AddMesh(grid_mesh(lambda x, y: 20.0, 50, 30, 90, 54, 8, 6), b.attrs("terrain:sebucan_src", "Sebucan::Source"))
    b.save("terrain.3dm")


if __name__ == "__main__":
    build_lindero()
    build_userdata()
    build_terrain()
