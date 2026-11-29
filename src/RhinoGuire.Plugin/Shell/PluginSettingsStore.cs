using Rhino;
using RhinoGuire.Core.Settings;

namespace RhinoGuire.Plugin.Shell;

/// <summary><see cref="ISettingsStore"/> over Rhino's per-user plug-in settings (<c>PlugIn.Settings</c>).</summary>
public sealed class PluginSettingsStore : ISettingsStore
{
    private readonly PersistentSettings _settings;

    public PluginSettingsStore(PersistentSettings settings) => _settings = settings;

    public string? GetString(string key) => _settings.TryGetString(key, out string value) ? value : null;

    public void SetString(string key, string? value)
    {
        if (value is null)
            _settings.DeleteItem(key);
        else
            _settings.SetString(key, value);
    }
}
