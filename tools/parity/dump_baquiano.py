#! python3
# -*- coding: utf-8 -*-
"""Golden dump for Baquiano (SearchData/Baquiano.py) on tests/fixtures/userdata.3dm.

Run inside Rhino 8:  _-RunPythonScript "<repo>/tools/parity/dump_baquiano.py"
Writes tests/golden/baquiano.json. The document's content is replaced by the fixture.
"""

import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import _golden as G
import importlib as _il; _il.reload(G)  # Rhino keeps modules loaded between runs

import rhinoscriptsyntax as rs

FIXTURE = "userdata.3dm"
doc = G.load_fixture(FIXTURE)
B = G.load_tool("SearchData/Baquiano.py", "Baquiano")

# (name, includes, excludes, scope) with conditions as (key, value, match_type).
# scope "all" = rs.AllObjects() like the "All objects" radio.
SEARCHES = [
    ("type_contains_door", [("Type", "door", "contains")], []),
    ("type_equals_Door", [("Type", "Door", "equals")], []),
    ("name_starts_d", [("Name", "d-", "starts_with")], []),
    ("name_ends_01", [("Name", "01", "ends_with")], []),
    ("floor_eg_not_door", [("Floor", "eg", "equals")], [("Type", "door", "equals")]),
    ("zone_not_north", [("Zone", "north", "not_equals")], []),
    ("status_not_contains_app", [("Status", "app", "not_contains")], []),
    ("name_not_starts_w", [("Name", "w", "not_starts_with")], []),
    ("name_not_ends_e", [("Name", "e", "not_ends_with")], []),
    ("umlaut", [("Name", "AUSSEN", "contains")], []),
    ("umlaut_exact", [("Name", "außenwand", "equals")], []),
    ("two_includes", [("Type", "window", "equals"), ("Floor", "og1", "equals")], []),
    ("exclude_any", [("Type", "o", "contains")], [("Zone", "south", "equals"), ("Status", "pending", "equals")]),
    ("missing_key", [("Nope", "x", "not_equals")], []),
    ("case_key", [("name", "lower", "contains")], []),
    ("padded_value", [("Type", "padded", "contains")], []),
    ("empty_status_equals", [("Status", "", "equals")], []),
]


def ids(results):
    return [str(r) for r in results]


cases = {}
G.run_safely(cases, "user_text_keys", B.get_all_user_text_keys)
G.run_safely(cases, "all_objects", lambda: ids(rs.AllObjects() or []))
for name, inc, exc in SEARCHES:
    def run(inc=inc, exc=exc):
        includes = [B.SearchCondition(k, v, m) for k, v, m in inc]
        excludes = [B.SearchCondition(k, v, m, is_exclude=True) for k, v, m in exc]
        return {
            "includes": [list(c) for c in inc],
            "excludes": [list(c) for c in exc],
            "results": ids(B.perform_search(rs.AllObjects() or [], includes, excludes)),
        }
    G.run_safely(cases, "search|" + name, run)

G.write_golden("baquiano", FIXTURE, cases, "SearchData/Baquiano.py v0.7", notes=[
    "Searches run over rs.AllObjects() (the 'All objects' scope); results keep that order.",
    "matches_value itself is covered by RhinoGuire.Core.Tests (WP-1B).",
])
doc.Modified = False
