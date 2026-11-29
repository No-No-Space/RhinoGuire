using Rhino.Commands;
using Rhino.DocObjects;
using Rhino.Input.Custom;

namespace RhinoGuire.Engine.Services;

/// <summary>The outcome of a pick: Rhino's result and the objects picked (empty unless <see cref="Ok"/>).</summary>
public sealed record PickResult(Result Result, IReadOnlyList<ObjRef> Objects)
{
    public bool Ok => Result == Result.Success && Objects.Count > 0;

    /// <summary>The first object picked, or null.</summary>
    public ObjRef? First => Objects.Count > 0 ? Objects[0] : null;

    public IReadOnlyList<Guid> Ids => Objects.Select(o => o.ObjectId).ToList();
}

/// <summary>
/// Viewport picking for tool panels (the <c>rs.GetObject</c> / <c>rs.GetObjects</c> calls of the Python tools).
/// Call from a panel button handler: WP-0 verified that <c>GetObject</c> started from a click returns control
/// to the panel (SPIKE.md item 5).
/// </summary>
public static class ObjectPicker
{
    /// <summary>Picks one object.</summary>
    /// <param name="prompt">Command-line prompt.</param>
    /// <param name="filter">Geometry filter (e.g. <c>ObjectType.Mesh | ObjectType.Brep</c>).</param>
    /// <param name="preselect">Accept an object that is already selected (<c>rs.GetObject(preselect=True)</c>).</param>
    /// <param name="geometryFilter">Optional extra test per object.</param>
    public static PickResult PickOne(string prompt, ObjectType filter = ObjectType.AnyObject, bool preselect = true,
        GetObjectGeometryFilter? geometryFilter = null) =>
        Pick(prompt, filter, preselect, geometryFilter, 1, 1);

    /// <summary>Picks one or more objects (Enter ends the pick).</summary>
    public static PickResult PickMany(string prompt, ObjectType filter = ObjectType.AnyObject, bool preselect = true,
        GetObjectGeometryFilter? geometryFilter = null) =>
        Pick(prompt, filter, preselect, geometryFilter, 1, 0);

    private static PickResult Pick(string prompt, ObjectType filter, bool preselect, GetObjectGeometryFilter? geometryFilter,
        int min, int max)
    {
        using var go = new GetObject();
        go.SetCommandPrompt(prompt);
        go.GeometryFilter = filter;
        if (geometryFilter != null) go.SetCustomGeometryFilter(geometryFilter);
        go.EnablePreSelect(preselect, true);
        go.SubObjectSelect = false;
        go.GroupSelect = true;
        go.DeselectAllBeforePostSelect = false;
        var res = go.GetMultiple(min, max);
        if (res != Rhino.Input.GetResult.Object || go.CommandResult() != Result.Success)
            return new PickResult(go.CommandResult() == Result.Success ? Result.Cancel : go.CommandResult(), Array.Empty<ObjRef>());
        return new PickResult(Result.Success, go.Objects().ToList());
    }
}
