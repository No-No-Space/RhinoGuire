#if DEBUG
using System.IO;
using Rhino;
using Rhino.DocObjects;
using Rhino.FileIO;
using Rhino.Geometry;

namespace RhinoGuire.Plugin.SelfTest;

/// <summary>
/// Replaces the document's content with a fixture's, exactly as <c>tools/parity/_golden.py</c> <c>load_fixture</c>
/// does for the golden dumps (opening a file would close the MCP slot): layouts closed, every object and block
/// definition removed, units and tolerance copied, the fixture's layers added with their ids in file order, other
/// layers purged, then the fixture's objects added with their ids and attributes.
/// </summary>
public static class FixtureLoader
{
    public static void Load(RhinoDoc doc, string path)
    {
        var file = File3dm.Read(path) ?? throw new IOException($"Cannot read fixture {path}");
        doc.Views.RedrawEnabled = false;
        try
        {
            foreach (var page in doc.Views.GetPageViews())
                page.Close();

            var settings = new ObjectEnumeratorSettings
            {
                HiddenObjects = true,
                LockedObjects = true,
                DeletedObjects = false,
                ReferenceObjects = true,
                IncludeLights = true,
                IncludeGrips = false,
                ActiveObjects = true,
            };
            foreach (var id in doc.Objects.GetObjectList(settings).Select(o => o.Id).ToList())
            {
                doc.Objects.Unlock(id, true);
                doc.Objects.Show(id, true);
                var obj = doc.Objects.FindId(id);
                if (obj != null) doc.Objects.Purge(obj);
            }
            foreach (var idef in doc.InstanceDefinitions.Where(d => d != null && !d.IsDeleted).ToList())
            {
                doc.InstanceDefinitions.Delete(idef.Index, true, true);
                doc.InstanceDefinitions.Purge(idef.Index);
            }

            doc.AdjustModelUnitSystem(file.Settings.ModelUnitSystem, false);
            doc.ModelAbsoluteTolerance = file.Settings.ModelAbsoluteTolerance;

            // Layers in file order (parents first). A layer id that was purged earlier in the session cannot be
            // reused, so Rhino may assign a new one: map file ids to document ids for the children's parent links.
            var indexMap = new Dictionary<int, int>();
            var idMap = new Dictionary<Guid, Guid>();
            var keep = new HashSet<Guid>();
            for (int i = 0; i < file.AllLayers.Count; i++)
            {
                var fl = file.AllLayers.FindIndex(i);
                Guid parent = fl.ParentLayerId == Guid.Empty ? Guid.Empty
                    : idMap.TryGetValue(fl.ParentLayerId, out var mapped) ? mapped : fl.ParentLayerId;
                var existing = doc.Layers.FindId(fl.Id);
                if (existing is { IsDeleted: false } && existing.Name == fl.Name && existing.ParentLayerId == parent)
                {
                    indexMap[i] = existing.Index;
                    idMap[fl.Id] = existing.Id;
                    keep.Add(existing.Id);
                    continue;
                }
                var layer = new Layer { Name = fl.Name, Id = fl.Id, ParentLayerId = parent, Color = fl.Color };
                int idx = doc.Layers.Add(layer);
                if (idx < 0) throw new InvalidOperationException($"Could not add layer {fl.FullPath}");
                indexMap[i] = idx;
                idMap[fl.Id] = doc.Layers[idx].Id;
                keep.Add(doc.Layers[idx].Id);
            }
            int first = indexMap.TryGetValue(0, out int f0) ? f0 : 0;
            doc.Layers.SetCurrentLayerIndex(first, true);

            bool changed = true;
            while (changed)
            {
                changed = false;
                foreach (var layer in doc.Layers.ToList())
                {
                    if (layer.IsDeleted || keep.Contains(layer.Id)) continue;
                    if (doc.Layers.Purge(layer.Index, true)) changed = true;
                }
            }

            foreach (var fo in file.Objects)
            {
                var attrs = fo.Attributes.Duplicate();
                attrs.LayerIndex = indexMap.TryGetValue(fo.Attributes.LayerIndex, out int li) ? li : first;
                var geom = fo.Geometry;
                if (geom is AnnotationBase ann)
                {
                    var dup = (AnnotationBase)ann.Duplicate();
                    dup.DimensionStyleId = doc.DimStyles.Current.Id;
                    geom = dup;
                }
                Guid added = doc.Objects.Add(geom, attrs);
                if (added == Guid.Empty)
                    throw new InvalidOperationException($"Could not add fixture object {fo.Id} ({geom.GetType().Name})");
                if (added != fo.Id)
                    throw new InvalidOperationException($"Fixture object {fo.Id} got a new id {added}; restart Rhino and rerun.");
            }
        }
        finally
        {
            doc.Views.RedrawEnabled = true;
        }
        doc.Views.Redraw();
        doc.Modified = false;
    }
}
#endif
