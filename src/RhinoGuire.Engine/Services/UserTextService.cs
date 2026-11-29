using Rhino;
using Rhino.DocObjects;
using RhinoGuire.Core.Formatting;

namespace RhinoGuire.Engine.Services;

/// <summary>Object attribute user text ("user strings") read straight from RhinoCommon.</summary>
public static class UserTextService
{
    /// <summary>
    /// Port of <c>get_all_user_text_keys</c> (Lindero l.160, Baquiano l.50): every user-text key on any
    /// object in the document, unique, sorted like Python's <c>sorted()</c> (code-point order).
    /// One pass over <c>doc.Objects</c>, no rhinoscriptsyntax round trips.
    /// </summary>
    public static IReadOnlyList<string> AllKeys(RhinoDoc doc)
    {
        var keys = new HashSet<string>(StringComparer.Ordinal);
        foreach (RhinoObject? obj in doc.Objects)
        {
            var strings = obj?.Attributes?.GetUserStrings();
            if (strings is null || strings.Count == 0) continue;
            foreach (string? key in strings.AllKeys)
                if (key != null) keys.Add(key);
        }
        return keys.OrderBy(k => k, PyStr.CodePointComparer).ToList();
    }

    /// <summary>
    /// The object's user text in stored order (Pregonero <c>get_object_user_text</c>); empty when none.
    /// </summary>
    public static IReadOnlyList<KeyValuePair<string, string>> GetAll(RhinoObject? obj)
    {
        var list = new List<KeyValuePair<string, string>>();
        var strings = obj?.Attributes?.GetUserStrings();
        if (strings is null) return list;
        foreach (string? key in strings.AllKeys)
            if (key != null)
                list.Add(new(key, obj!.Attributes.GetUserString(key) ?? string.Empty));
        return list;
    }

    /// <summary>The object's keys in stored order (<c>rs.GetUserText(obj)</c> without a key).</summary>
    public static IReadOnlyList<string> Keys(RhinoObject? obj)
    {
        var strings = obj?.Attributes?.GetUserStrings();
        return strings is null ? Array.Empty<string>() : strings.AllKeys.Where(k => k != null).Select(k => k!).ToList();
    }

    /// <summary><c>rs.GetUserText(id, key)</c>: the value, or null when the object or key is missing.</summary>
    public static string? Get(RhinoDoc doc, Guid id, string key) => doc.Objects.FindId(id)?.Attributes?.GetUserString(key);

    /// <summary>
    /// <c>rs.SetUserText(id, key, value)</c>: sets the value (null deletes the key) on a copy of the attributes
    /// and commits it, so the change is undoable. Returns false when the object is missing.
    /// </summary>
    public static bool Set(RhinoDoc doc, Guid id, string key, string? value)
    {
        var obj = doc.Objects.FindId(id);
        if (obj is null) return false;
        var attrs = obj.Attributes.Duplicate();
        if (!attrs.SetUserString(key, value)) return false;
        return doc.Objects.ModifyAttributes(obj, attrs, true);
    }
}
