#! python3
# r: openpyxl
# -*- coding: utf-8 -*-
"""Golden dump for Arriero (DataExporterImporter/Arriero.py) on tests/fixtures/userdata.3dm.

Run inside Rhino 8:  _-RunPythonScript "<repo>/tools/parity/dump_arriero.py"
Writes tests/golden/arriero.json. The document's content is replaced by the fixture.

Arriero's export/import functions talk to the user (object pick, file dialogs, message
boxes). The dump replaces exactly those calls: GetObjects returns every object in
document order, Save/OpenFileName return files in %TEMP%, and message boxes are recorded
(and answered "No"). Everything else runs unchanged.
"""

import os
import sys
import uuid

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import _golden as G
import importlib as _il; _il.reload(G)  # Rhino keeps modules loaded between runs

import rhinoscriptsyntax as rs
import scriptcontext as sc
import openpyxl

FIXTURE = "userdata.3dm"
NS = uuid.UUID("6f1d2b1e-4c0a-4b8e-9a51-2d7c1e0f9a00")
TMP = G.temp_dir("arriero")


def gid(name):
    return str(uuid.uuid5(NS, "userdata:" + name))


doc = G.load_fixture(FIXTURE)
A = G.load_tool("DataExporterImporter/Arriero.py", "Arriero")


class _Box(object):
    messages = []

    @staticmethod
    def Show(text, *args):
        _Box.messages.append(text)
        return "No"


class _Forms(object):
    MessageBox = _Box

    class MessageBoxButtons(object):
        OK = "OK"
        YesNo = "YesNo"

    class MessageBoxType(object):
        Information = Warning = Error = Question = "type"

    class MessageBoxResult(object):
        Yes = "Yes"
        No = "No"


A.forms = _Forms

_orig = {name: getattr(rs, name) for name in ("GetObjects", "SaveFileName", "OpenFileName", "SelectedObjects")}
_state = {"save": None, "open": None, "selected": None}
rs.GetObjects = lambda *a, **k: [o.Id for o in sc.doc.Objects]
rs.SaveFileName = lambda *a, **k: _state["save"]
rs.OpenFileName = lambda *a, **k: _state["open"]
rs.SelectedObjects = lambda *a, **k: _state["selected"] if _state["selected"] is not None else _orig["SelectedObjects"](*a, **k)


def read_rows(path):
    wb = openpyxl.load_workbook(path)
    ws = wb.active
    rows = [[c for c in row] for row in ws.iter_rows(values_only=True)]
    title = ws.title
    wb.close()
    return {"sheet": title, "rows": rows}


def snapshot():
    return {str(o.Id): [[k, o.Attributes.GetUserString(k)] for k in (o.Attributes.GetUserStrings().AllKeys or [])] for o in sc.doc.Objects}


def restore(snap):
    for o in list(sc.doc.Objects):
        attrs = o.Attributes.Duplicate()
        attrs.DeleteAllUserStrings()
        for k, v in snap.get(str(o.Id), []):
            attrs.SetUserString(k, v)
        sc.doc.Objects.ModifyAttributes(o, attrs, True)


def user_text_by_object():
    """{id: {key: value}} with keys sorted, for a stable comparison."""
    out = {}
    for o in sc.doc.Objects:
        keys = sorted(o.Attributes.GetUserStrings().AllKeys or [])
        out[str(o.Id)] = {k: o.Attributes.GetUserString(k) for k in keys}
    return out


cases = {}


def run_export():
    _state["save"] = os.path.join(TMP, "export.xlsx")
    if os.path.exists(_state["save"]):
        os.remove(_state["save"])
    _Box.messages = []
    A.export_data_to_excel()
    return {"workbook": read_rows(_state["save"]), "messages": len(_Box.messages)}


G.run_safely(cases, "export", run_export)

# Import workbook: GUID first, edits, empty cells, numbers, a new key, unknown and invalid GUIDs.
IMPORT_ROWS = [
    ["GUID", "Type", "Name", "Status", "NewKey", "Zone"],
    [gid("door_01"), "Door", "D-01 edited", None, "new A", "North"],
    [gid("door_02"), "door", None, "Approved", None, ""],
    [gid("window_01"), "Window", "W-01", "   ", 5, None],
    [gid("wall_01"), None, "Außenwand", "Done", 2.5, "West"],
    [gid("bare_box"), "Box", None, None, "x", None],
    [gid("point_01"), None, None, None, None, None],
    ["00000000-0000-0000-0000-000000000001", "Ghost", "x", None, None, None],
    ["not-a-guid", "Bad", "x", None, None, None],
    [None, "No guid", None, None, None, None],
]


def write_import_workbook():
    path = os.path.join(TMP, "import.xlsx")
    wb = openpyxl.Workbook()
    ws = wb.active
    for r in IMPORT_ROWS:
        ws.append(r)
    wb.save(path)
    return path


SCENARIOS = [
    ("create_keys", dict(create_backup=False, create_missing_keys=True, update_empty=False, placeholder="", only_selected=False), None),
    ("no_create", dict(create_backup=False, create_missing_keys=False, update_empty=False, placeholder="", only_selected=False), None),
    ("empty_deletes", dict(create_backup=False, create_missing_keys=True, update_empty=True, placeholder="", only_selected=False), None),
    ("empty_placeholder", dict(create_backup=False, create_missing_keys=True, update_empty=True, placeholder="TBD", only_selected=False), None),
    ("only_selected", dict(create_backup=False, create_missing_keys=True, update_empty=True, placeholder="TBD", only_selected=True),
     [gid("door_01"), gid("bare_box")]),
    ("only_selected_none", dict(create_backup=False, create_missing_keys=True, update_empty=False, placeholder="", only_selected=True), []),
]

import_path = write_import_workbook()
original = snapshot()
for name, kwargs, selection in SCENARIOS:
    def run(kwargs=kwargs, selection=selection):
        _state["open"] = import_path
        _state["selected"] = selection
        _Box.messages = []
        try:
            A.import_data_from_excel(**kwargs)
            return {"options": kwargs, "selection": selection, "messages": list(_Box.messages), "user_text": user_text_by_object()}
        finally:
            _state["selected"] = None
            restore(original)
    G.run_safely(cases, "import|" + name, run)

for name, fn in _orig.items():
    setattr(rs, name, fn)

G.write_golden("arriero", FIXTURE, cases, "DataExporterImporter/Arriero.py", notes=[
    "Export: GetObjects returns every object in document order; the workbook is read back with openpyxl (values_only).",
    "Import: the workbook in IMPORT_ROWS (this script) is imported once per scenario; the document is restored between scenarios.",
    "The timestamped backup (create_backup) is answered 'No' in every scenario: it only re-runs export.",
])
doc.Modified = False
