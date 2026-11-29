using Rhino;
using Rhino.DocObjects;
using RhinoGuire.Core.Formatting;

namespace RhinoGuire.Engine.Services;

/// <summary>A layer and its sub-layers.</summary>
/// <param name="FullPath">"Parent::Child" path.</param>
/// <param name="Name">Own name (last segment).</param>
/// <param name="Index">Layer table index.</param>
/// <param name="Id">Layer id.</param>
/// <param name="Children">Direct sub-layers, in layer-table order.</param>
public sealed record LayerNode(string FullPath, string Name, int Index, Guid Id, IReadOnlyList<LayerNode> Children);

/// <summary>Layer table helpers (the rhinoscriptsyntax calls the tools make, without rhinoscriptsyntax).</summary>
public static class LayerService
{
    /// <summary>Separator of layer full paths.</summary>
    public const string Sep = "::";

    /// <summary><c>rs.LayerNames()</c>: full paths of every non-deleted layer, in layer-table order.</summary>
    public static IReadOnlyList<string> FullPaths(RhinoDoc doc) =>
        doc.Layers.Where(l => l != null && !l.IsDeleted).Select(l => l.FullPath).ToList();

    /// <summary>Lindero <c>all_layer_names</c>: <see cref="FullPaths"/> sorted like Python <c>sorted()</c>.</summary>
    public static IReadOnlyList<string> SortedFullPaths(RhinoDoc doc) =>
        FullPaths(doc).OrderBy(p => p, PyStr.CodePointComparer).ToList();

    /// <summary>Lindero <c>get_child_layers</c>: full paths of the direct children of <paramref name="parent"/>, sorted.</summary>
    public static IReadOnlyList<string> ChildLayers(RhinoDoc doc, string parent)
    {
        string prefix = parent + Sep;
        return FullPaths(doc)
            .Where(n => n.StartsWith(prefix, StringComparison.Ordinal) && !n.Substring(prefix.Length).Contains(Sep, StringComparison.Ordinal))
            .OrderBy(n => n, PyStr.CodePointComparer)
            .ToList();
    }

    /// <summary>The layer tree: root layers with their sub-layers, in layer-table order; deleted layers left out.</summary>
    public static IReadOnlyList<LayerNode> Tree(RhinoDoc doc)
    {
        var layers = doc.Layers.Where(l => l != null && !l.IsDeleted).ToList();
        var byParent = layers.GroupBy(l => l.ParentLayerId).ToDictionary(g => g.Key, g => g.ToList());

        LayerNode Build(Layer l) => new(l.FullPath, l.Name, l.Index, l.Id,
            byParent.TryGetValue(l.Id, out var kids) ? kids.Select(Build).ToList() : Array.Empty<LayerNode>());

        return byParent.TryGetValue(Guid.Empty, out var roots) ? roots.Select(Build).ToList() : Array.Empty<LayerNode>();
    }

    /// <summary>The non-deleted layer with this full path (exact match), or null.</summary>
    public static Layer? Find(RhinoDoc doc, string fullPath)
    {
        int index = doc.Layers.FindByFullPath(fullPath, RhinoMath.UnsetIntIndex);
        if (index < 0) return null;
        var layer = doc.Layers[index];
        return layer is { IsDeleted: false } ? layer : null;
    }

    /// <summary>
    /// <c>rs.ObjectsByLayer(name)</c>: objects directly on the layer (not on its sub-layers), in the order
    /// Rhino's layer lookup returns them. Empty when the layer does not exist.
    /// </summary>
    public static IReadOnlyList<RhinoObject> ObjectsOnLayer(RhinoDoc doc, string fullPath)
    {
        var layer = Find(doc, fullPath);
        if (layer is null) return Array.Empty<RhinoObject>();
        return doc.Objects.FindByLayer(layer) ?? Array.Empty<RhinoObject>();
    }

    /// <summary>
    /// Port of TerrainTools <c>_widgets.ensure_layer</c>: makes sure a (possibly nested, "::"-separated)
    /// layer exists, creating every missing level under its parent. Returns the layer index.
    /// </summary>
    public static int EnsureLayer(RhinoDoc doc, string fullName)
    {
        if (string.IsNullOrWhiteSpace(fullName))
            throw new ArgumentException("Layer name is empty.", nameof(fullName));

        string path = "";
        Guid parentId = Guid.Empty;
        int index = -1;
        foreach (string part in fullName.Split(Sep))
        {
            path = path.Length == 0 ? part : path + Sep + part;
            var existing = Find(doc, path);
            if (existing != null)
            {
                index = existing.Index;
                parentId = existing.Id;
                continue;
            }
            var layer = new Layer { Name = part, ParentLayerId = parentId };
            index = doc.Layers.Add(layer);
            if (index < 0)
                throw new InvalidOperationException($"Could not create layer '{path}'.");
            parentId = doc.Layers[index].Id;
        }
        return index;
    }
}
