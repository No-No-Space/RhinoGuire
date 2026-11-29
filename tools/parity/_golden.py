# -*- coding: utf-8 -*-
"""Shared helpers for the golden-dump scripts (tools/parity/dump_<tool>.py).

The dump scripts run inside Rhino 8 (``_-RunPythonScript "<path>"``), import the
Python tools' own calculation functions, run them on a fixture from tests/fixtures/
and write tests/golden/<tool>.json. RGSelfTest (C#) loads the same fixture the same
way and compares its engine's output with that file.

Fixture loading: opening a file closes the MCP slot, so instead ``load_fixture``
replaces the current document's content with the fixture's: units and tolerance,
layers (same ids, names, hierarchy, order) and objects (same ids and attributes).
Layers that are not in the fixture are purged, so layer lists match exactly.
RhinoGuire.Plugin's SelfTest/FixtureLoader.cs does the same in C#.
"""

import datetime
import importlib.util
import json
import math
import os
import sys
import tempfile

import Rhino
import Rhino.Geometry as rg
import scriptcontext as sc
import System

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.normpath(os.path.join(HERE, "..", ".."))
FIXTURES = os.path.join(ROOT, "tests", "fixtures")
GOLDEN = os.path.join(ROOT, "tests", "golden")

if ROOT not in sys.path:
    sys.path.insert(0, ROOT)


# ---------------------------------------------------------------------------
# Tool modules
# ---------------------------------------------------------------------------

def load_tool(rel_path, module_name):
    """Import a tool script by path without running its main() (``__name__`` != "__main__")."""
    path = os.path.join(ROOT, rel_path)
    spec = importlib.util.spec_from_file_location(module_name, path)
    mod = importlib.util.module_from_spec(spec)
    sys.modules[module_name] = mod
    spec.loader.exec_module(mod)
    neutralise_prefs(mod)
    return mod


def neutralise_prefs(mod):
    """Never touch the repo's _prefs.json from a dump: folder memory reads None, writes nothing."""
    from ui import theme as _t
    _t.prefs_get = lambda key, fallback=None: fallback
    _t.prefs_set = lambda key, path: None
    for name in ("_prefs_get", "_prefs_set"):
        if hasattr(mod, name):
            setattr(mod, name, getattr(_t, name.lstrip("_")))


def temp_dir(tool):
    d = os.path.join(tempfile.gettempdir(), "RhinoGuire", "parity", tool)
    if not os.path.isdir(d):
        os.makedirs(d)
    return d


# ---------------------------------------------------------------------------
# Fixture loading
# ---------------------------------------------------------------------------

def load_fixture(file_name):
    """Replace the active document's content with tests/fixtures/<file_name>. Returns the doc."""
    doc = sc.doc
    path = os.path.join(FIXTURES, file_name)
    f = Rhino.FileIO.File3dm.Read(path)
    if f is None:
        raise IOError("Cannot read fixture " + path)

    doc.Views.RedrawEnabled = False
    try:
        # 1. Close layouts (their details live on template layers), then remove every object,
        #    including hidden, locked and reference objects and lights.
        for page in list(doc.Views.GetPageViews()):
            page.Close()
        settings = Rhino.DocObjects.ObjectEnumeratorSettings()
        settings.HiddenObjects = True
        settings.LockedObjects = True
        settings.DeletedObjects = False
        settings.ReferenceObjects = True
        settings.IncludeLights = True
        settings.IncludeGrips = False
        settings.ActiveObjects = True
        ids = [o.Id for o in doc.Objects.GetObjectList(settings)]
        for oid in ids:
            doc.Objects.Unlock(oid, True)
            doc.Objects.Show(oid, True)
            obj = doc.Objects.FindId(oid)
            if obj is not None:
                doc.Objects.Purge(obj)
        # Block definitions keep their layers alive; the fixtures have none.
        for idef in list(doc.InstanceDefinitions):
            if idef is not None and not idef.IsDeleted:
                doc.InstanceDefinitions.Delete(idef.Index, True, True)
                doc.InstanceDefinitions.Purge(idef.Index)
        # 2. Units and tolerance (no scaling: the document is empty).
        doc.AdjustModelUnitSystem(f.Settings.ModelUnitSystem, False)
        doc.ModelAbsoluteTolerance = f.Settings.ModelAbsoluteTolerance
        # 3. Layers: add the fixture's layers in file order, then purge the others.
        # Layers in file order (parents first). A layer id purged earlier in the session cannot be reused,
        # so Rhino may assign a new one: map file ids to document ids for the children's parent links.
        index_map = {}
        id_map = {}
        keep = set()
        for i in range(f.AllLayers.Count):
            fl = f.AllLayers.FindIndex(i)
            parent = System.Guid.Empty if fl.ParentLayerId == System.Guid.Empty else id_map.get(str(fl.ParentLayerId), fl.ParentLayerId)
            existing = doc.Layers.FindId(fl.Id)
            if existing is not None and not existing.IsDeleted and existing.Name == fl.Name and existing.ParentLayerId == parent:
                index_map[i] = existing.Index
                id_map[str(fl.Id)] = existing.Id
                keep.add(str(existing.Id))
                continue
            lay = Rhino.DocObjects.Layer()
            lay.Name = fl.Name
            lay.Id = fl.Id
            lay.ParentLayerId = parent
            lay.Color = fl.Color
            idx = doc.Layers.Add(lay)
            if idx < 0:
                raise RuntimeError("Could not add layer %s" % fl.FullPath)
            index_map[i] = idx
            id_map[str(fl.Id)] = doc.Layers[idx].Id
            keep.add(str(doc.Layers[idx].Id))
        first = index_map.get(0, 0)
        doc.Layers.SetCurrentLayerIndex(first, True)
        # Purge non-fixture layers, children first (repeat until nothing changes).
        changed = True
        while changed:
            changed = False
            for lay in list(doc.Layers):
                if lay.IsDeleted or str(lay.Id) in keep:
                    continue
                if doc.Layers.Purge(lay.Index, True):
                    changed = True
        # 4. Objects with their attributes and ids.
        for fo in f.Objects:
            attrs = fo.Attributes.Duplicate()
            attrs.LayerIndex = index_map.get(fo.Attributes.LayerIndex, first)
            geom = fo.Geometry
            if isinstance(geom, rg.AnnotationBase):
                # The file's dimension style is not in the document: use the current one.
                geom = geom.Duplicate()
                geom.DimensionStyleId = doc.DimStyles.Current.Id
            if doc.Objects.Add(geom, attrs) == System.Guid.Empty:
                raise RuntimeError("Could not add fixture object %s (%s)" % (fo.Id, type(geom).__name__))
        doc.Views.RedrawEnabled = True
        doc.Views.Redraw()
    finally:
        doc.Views.RedrawEnabled = True
    doc.Modified = False
    return doc


def fixture_object_ids(doc=None):
    """Object ids in document order (normal objects)."""
    doc = doc or sc.doc
    return [o.Id for o in doc.Objects]


# ---------------------------------------------------------------------------
# JSON output
# ---------------------------------------------------------------------------

def jsonable(v):
    """Convert results to JSON: Guids -> str, tuples -> lists, geometry -> coordinates, non-finite -> strings."""
    if v is None or isinstance(v, (bool, str)):
        return v
    if isinstance(v, int):
        return v
    if isinstance(v, float):
        if math.isnan(v):
            return "NaN"
        if math.isinf(v):
            return "Infinity" if v > 0 else "-Infinity"
        return v
    if isinstance(v, dict):
        return {str(k): jsonable(x) for k, x in v.items()}
    if isinstance(v, (list, tuple, set)):
        return [jsonable(x) for x in v]
    if isinstance(v, System.Guid):
        return str(v)
    if isinstance(v, (rg.Point3d, rg.Point3f, rg.Vector3d)):
        return [jsonable(float(v.X)), jsonable(float(v.Y)), jsonable(float(v.Z))]
    if isinstance(v, System.Enum):
        return str(v)
    try:
        return float(v)
    except Exception:
        return str(v)


def write_golden(tool, fixture, cases, python_source, notes=None, compact=False):
    """Write tests/golden/<tool>.json (compact: one line per case, for large grids)."""
    if not os.path.isdir(GOLDEN):
        os.makedirs(GOLDEN)
    doc = {
        "tool": tool,
        "fixture": fixture,
        "python": python_source,
        "generated": datetime.datetime.now().strftime("%Y-%m-%d"),
        "rhino": str(Rhino.RhinoApp.Version),
        "notes": notes or [],
        "cases": jsonable(cases),
    }
    path = os.path.join(GOLDEN, tool + ".json")
    with open(path, "w", encoding="utf-8") as fh:
        if not compact:
            json.dump(doc, fh, indent=1, ensure_ascii=False, allow_nan=False, sort_keys=False)
        else:
            head = {k: v for k, v in doc.items() if k != "cases"}
            text = json.dumps(head, indent=1, ensure_ascii=False, allow_nan=False)
            parts = ["  %s: %s" % (json.dumps(name, ensure_ascii=False),
                                   json.dumps(value, ensure_ascii=False, allow_nan=False, separators=(",", ":")))
                     for name, value in doc["cases"].items()]
            fh.write(text[:-2] + ',\n "cases": {\n' + ",\n".join(parts) + "\n }\n}")
        fh.write("\n")
    print("golden: %s (%d cases)" % (path, len(cases)))
    return path


def run_safely(cases, name, fn):
    """cases[name] = fn(); a failure is recorded as {"error": ...} instead of aborting the dump."""
    try:
        cases[name] = fn()
    except Exception as e:  # keep going: one broken case must not hide the others
        import traceback
        cases[name] = {"error": "%s: %s" % (type(e).__name__, e)}
        print("case %s failed:\n%s" % (name, traceback.format_exc()))
