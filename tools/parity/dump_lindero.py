#! python3
# r: openpyxl
# -*- coding: utf-8 -*-
"""Golden dump for Lindero (AreaMeasurer/Lindero.py) on tests/fixtures/lindero_stack.3dm.

Run inside Rhino 8:  _-RunPythonScript "<repo>/tools/parity/dump_lindero.py"
Writes tests/golden/lindero.json. The document's content is replaced by the fixture.
"""

import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import _golden as G
import importlib as _il; _il.reload(G)  # Rhino keeps modules loaded between runs

import rhinoscriptsyntax as rs
import scriptcontext as sc

FIXTURE = "lindero_stack.3dm"
PARENT = "Building"

doc = G.load_fixture(FIXTURE)
L = G.load_tool("AreaMeasurer/Lindero.py", "Lindero")
lp = L._lp
import uuid
NS = uuid.UUID("6f1d2b1e-4c0a-4b8e-9a51-2d7c1e0f9a00")


def gid(name):
    import System
    return System.Guid(str(uuid.uuid5(NS, "lindero:" + name)))


cases = {}

# Model helpers and the layer contract.
G.run_safely(cases, "layer_names", L.all_layer_names)
G.run_safely(cases, "user_text_keys", L.get_all_user_text_keys)
G.run_safely(cases, "unit_label", L.unit_label)
G.run_safely(cases, "child_layers", lambda: L.get_child_layers(PARENT))
G.run_safely(cases, "partition", lambda: dict(zip(("included", "ignored"), lp.partition(PARENT, rs.LayerNames() or [], "_"))))
G.run_safely(cases, "preview_hierarchy", lambda: L.preview_hierarchy(PARENT))
G.run_safely(cases, "preview_hierarchy_no_prefix", lambda: L.preview_hierarchy(PARENT, ignore_prefix=""))

# Per-object geometry.
ids = [o.Id for o in doc.Objects]
G.run_safely(cases, "footprint_area", lambda: {str(g): L.get_footprint_area(g) for g in ids})
G.run_safely(cases, "bottom_z", lambda: {str(g): L.get_object_bottom_z(g) for g in ids})
G.run_safely(cases, "combined_area_eg_nuf", lambda: list(L.combined_area([gid("eg_nuf_a"), gid("eg_nuf_b"), gid("eg_nuf_ring")])))
G.run_safely(cases, "combined_area_all_eg", lambda: list(L.combined_area(
    [gid(n) for n in ("eg_nuf_a", "eg_nuf_b", "eg_nuf_ring", "eg_vf_a", "eg_vf_curve", "eg_vf_hatch")])))

# S1: selected objects (two EG categories at the same elevation -> z warning).
S1_SELECTION = ["eg_nuf_a", "eg_nuf_b", "eg_vf_a", "eg_nuf_ring", "eg_vf_curve", "eg_vf_hatch", "og1_tf", "og1_nuf_a"]


def run_s1():
    rs.UnselectAllObjects()
    rs.SelectObjects([gid(n) for n in S1_SELECTION])
    try:
        return L.calc_s1("Raum")
    finally:
        rs.UnselectAllObjects()


G.run_safely(cases, "s1", run_s1)

# S2: every layer under the parent, and the parent and an empty name.
for layer in [n for n in L.all_layer_names() if n.startswith(PARENT)]:
    G.run_safely(cases, "s2|" + layer, lambda layer=layer: L.calc_s2(layer, "Raum"))
G.run_safely(cases, "s2|Building::OG 01::NUF 1|ztol0.1", lambda: L.calc_s2("Building::OG 01::NUF 1", "Raum", z_height_tol=0.1))

# S3: layer hierarchy.
G.run_safely(cases, "s3", lambda: L.calc_s3(PARENT, "Raum"))
G.run_safely(cases, "s3|ztol0.1", lambda: L.calc_s3(PARENT, "Raum", z_height_tol=0.1))
G.run_safely(cases, "s3|no_prefix", lambda: L.calc_s3(PARENT, "Nutzung", ignore_prefix=""))
G.run_safely(cases, "s3|missing_parent", lambda: L.calc_s3("Nope", "Raum"))

# S4: custom aggregation.
S4 = {
    "layer1_nutzung": [(L.DIM_LAYER, 1), (L.DIM_USERTEXT, "Nutzung")],
    "level_category": [(L.DIM_LEVEL, None), (L.DIM_CATEGORY, None)],
    "raum": [(L.DIM_USERTEXT, "Raum")],
    "layer3": [(L.DIM_LAYER, 3)],
    "empty": [],
}
for name, dims in S4.items():
    G.run_safely(cases, "s4|" + name, lambda dims=dims: L.calc_s4(PARENT, dims))

# R1/R2: targets in both formats, brutto and netto.
TARGETS = {
    "NUF 1": {"brutto": 900.0, "netto": 400.0},
    "VF": 100.0,
    "TF": {"brutto": 30.0, "netto": None},
}
G.run_safely(cases, "r|category|brutto", lambda: L.calc_r(PARENT, (L.DIM_CATEGORY, None), TARGETS))
G.run_safely(cases, "r|category|netto", lambda: L.calc_r(PARENT, (L.DIM_CATEGORY, None), TARGETS, metric="netto"))
G.run_safely(cases, "r|category|factor0", lambda: L.calc_r(PARENT, (L.DIM_CATEGORY, None), TARGETS, factor=0.0, metric="netto"))
G.run_safely(cases, "r|level|brutto", lambda: L.calc_r(PARENT, (L.DIM_LEVEL, None), {"EG 00": 1000.0}))
G.run_safely(cases, "r|nutzung|brutto", lambda: L.calc_r(PARENT, (L.DIM_USERTEXT, "Nutzung"), {"Office": 800.0}, factor=1.5))

# Label and dimension helpers.
G.run_safely(cases, "labels", lambda: {str(g): L._label(g, "Raum") for g in ids})
G.run_safely(cases, "clean_label", lambda: {s: L._clean_label(s) for s in ["Büro", " Büro ", "A​B", "﻿X", "", "ﬁ"]})
G.run_safely(cases, "dim_label", lambda: [L._dim_label(d) for d in [(L.DIM_LEVEL, None), (L.DIM_CATEGORY, None), (L.DIM_LAYER, 2), (L.DIM_USERTEXT, "Raum"), (L.DIM_USERTEXT, "")]])

G.write_golden("lindero", FIXTURE, cases, "AreaMeasurer/Lindero.py v" + L.__version__, notes=[
    "Object ids are deterministic (tools/parity/build_fixtures.py); results keyed by id are stable across rebuilds.",
    "s1 selects: " + ", ".join(S1_SELECTION) + ".",
    "Excel layouts (_xl_s1.._xl_s4) are not dumped yet: they write files; WP-2H-1 compares workbooks cell by cell.",
])
doc.Modified = False
