#! python3
# r: openpyxl
# -*- coding: utf-8 -*-
"""Golden dump for Chivito (DataVisualization/Chivito.py) on tests/fixtures/userdata.3dm.

Run inside Rhino 8:  _-RunPythonScript "<repo>/tools/parity/dump_chivito.py"
Writes tests/golden/chivito.json. The document's content is replaced by the fixture.
Workbooks are written to %TEMP%\\RhinoGuire\\parity\\chivito.
"""

import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import _golden as G
import importlib as _il; _il.reload(G)  # Rhino keeps modules loaded between runs

import scriptcontext as sc
import openpyxl

FIXTURE = "userdata.3dm"
TMP = G.temp_dir("chivito")
doc = G.load_fixture(FIXTURE)
C = G.load_tool("DataVisualization/Chivito.py", "Chivito")

objects = [o.Id for o in sc.doc.Objects]


def read_rows(path):
    wb = openpyxl.load_workbook(path)
    ws = wb.active
    rows = [[c for c in row] for row in ws.iter_rows(values_only=True)]
    widths = {k: v.width for k, v in ws.column_dimensions.items()}
    bold = [bool(c.font.bold) for c in ws[1]]
    fill = [c.fill.start_color.rgb if c.fill and c.fill.fill_type else None for c in ws[1]]
    title = ws.title
    wb.close()
    return {"sheet": title, "rows": rows, "widths": widths, "header_bold": bold, "header_fill": fill}


def write_rows(path, rows):
    wb = openpyxl.Workbook()
    ws = wb.active
    for r in rows:
        ws.append(r)
    wb.save(path)
    return path


def colours():
    out = {}
    for o in sc.doc.Objects:
        c = o.Attributes.ObjectColor
        out[str(o.Id)] = {"source": str(o.Attributes.ColorSource), "rgba": [c.R, c.G, c.B, c.A]}
    return out


cases = {}

# Step 1: key template workbook -> keys, applied without overwriting.
TEMPLATE_ROWS = [
    ["Key", "Default"],
    ["Status", "Open"],
    ["  Priority ", " High "],
    ["Zone", None],
    [None, "orphan default"],
    ["Count", 3],
    ["Type", "Overwritten?"],
]
template_path = write_rows(os.path.join(TMP, "template.xlsx"), TEMPLATE_ROWS)
G.run_safely(cases, "read_keys_from_excel", lambda: C.read_keys_from_excel(template_path))


def run_apply_keys():
    keys = C.read_keys_from_excel(template_path)
    stats = C.apply_keys_to_objects(objects, keys)
    after = {str(o.Id): {k: o.Attributes.GetUserString(k) for k in sorted(o.Attributes.GetUserStrings().AllKeys or [])} for o in sc.doc.Objects}
    return {"stats": stats, "user_text": after}


# Step 2 / 3 run on the fixture's original user text, so apply_keys runs last on a fresh load.
G.run_safely(cases, "collect_unique_values", lambda: C.collect_unique_values(objects))


def run_write_map():
    path = os.path.join(TMP, "colormap.xlsx")
    if os.path.exists(path):
        os.remove(path)
    kv = C.collect_unique_values(objects)
    n1 = C.write_color_map_excel(path, kv)
    first = read_rows(path)
    # Fill in colours for some rows, then write again: existing colours must be preserved.
    wb = openpyxl.load_workbook(path)
    ws = wb.active
    for r in range(2, ws.max_row + 1):
        if ws.cell(r, 1).value == "Type":
            ws.cell(r, 3, 10 * r)
            ws.cell(r, 4, 20)
            ws.cell(r, 5, 30)
            ws.cell(r, 6, 128 if r % 2 else None)
    ws.append(["Gone", "stale", 1, 2, 3, 4])
    wb.save(path)
    wb.close()
    n2 = C.write_color_map_excel(path, kv)
    return {"rows_first": n1, "first": first, "rows_second": n2, "second": read_rows(path)}


G.run_safely(cases, "write_color_map_excel", run_write_map)

MAP_ROWS = [
    ["Key", "Value", "R", "G", "B", "A"],
    ["Type", "Door", 200, 30, 30, 255],
    ["Type", "door", 0, 0, 255, None],
    ["Type", "Window", 300, -5, "12", 100],
    ["Type", "Wall", None, None, None, None],
    ["Type", "Room", "abc", 1, 2, 3],
    ["Type", "Unused value", 1, 2, 3, 4],
    ["Zone", "North", 10, 20, 30, 40],
    ["  Floor ", " EG ", 5.7, 6.2, 7, 8],
    ["", "No key", 1, 1, 1, 1],
    ["Short", "row", 1, 2],
]
map_path = write_rows(os.path.join(TMP, "colormap_input.xlsx"), MAP_ROWS)
G.run_safely(cases, "read_color_map_from_excel", lambda: C.read_color_map_from_excel(map_path))
G.run_safely(cases, "analyze|Type", lambda: {k: ([str(g) for g in v] if isinstance(v, list) else {kk: [str(g) for g in vv] for kk, vv in v.items()})
                                             for k, v in C.analyze_objects_for_key(objects, "Type").items()})
G.run_safely(cases, "analyze|Zone", lambda: {k: ([str(g) for g in v] if isinstance(v, list) else {kk: [str(g) for g in vv] for kk, vv in v.items()})
                                             for k, v in C.analyze_objects_for_key(objects, "Zone").items()})


def run_apply_colours(key):
    cmap = C.read_color_map_from_excel(map_path)
    stats = C.apply_colors_to_objects(objects, key, cmap, (128, 128, 128))
    stats["missing_color_definition"] = [[v, [str(g) for g in objs]] for v, objs in stats["missing_color_definition"]]
    return {"stats": stats, "colours": colours()}


G.run_safely(cases, "apply_colors|Type", lambda: run_apply_colours("Type"))
G.run_safely(cases, "apply_colors|Floor", lambda: run_apply_colours("Floor"))
G.run_safely(cases, "apply_keys_to_objects", run_apply_keys)

G.write_golden("chivito", FIXTURE, cases, "DataVisualization/Chivito.py", notes=[
    "Input workbooks are built by this script (TEMPLATE_ROWS, MAP_ROWS); output workbooks are read back with openpyxl.",
    "apply_colors runs Type then Floor on the same document: the second starts from the first's colours.",
    "The legend PNG (on_export_legend_clicked) and the colour scheme generator are UI code and not dumped; WP-2E compares them visually.",
])
doc.Modified = False
