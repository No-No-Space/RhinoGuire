namespace RhinoGuire.Core.Settings;

/// <summary>
/// A string key/value store. The plug-in backs it with Rhino's <c>PlugIn.Settings</c>
/// (persisted per user); tests use <see cref="MemorySettingsStore"/>.
/// </summary>
public interface ISettingsStore
{
    /// <summary>The value stored under <paramref name="key"/>, or null when there is none.</summary>
    string? GetString(string key);

    /// <summary>Stores <paramref name="value"/>; null removes the key.</summary>
    void SetString(string key, string? value);
}

/// <summary>An in-memory <see cref="ISettingsStore"/>.</summary>
public sealed class MemorySettingsStore : ISettingsStore
{
    private readonly Dictionary<string, string> _values = new(StringComparer.Ordinal);

    public IReadOnlyDictionary<string, string> Values => _values;

    public string? GetString(string key) => _values.TryGetValue(key, out var v) ? v : null;

    public void SetString(string key, string? value)
    {
        if (value is null)
            _values.Remove(key);
        else
            _values[key] = value;
    }
}
