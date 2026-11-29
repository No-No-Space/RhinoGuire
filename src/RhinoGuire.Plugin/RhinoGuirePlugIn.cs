using System;
using System.Drawing;
using System.IO;
using Rhino;
using Rhino.PlugIns;
using Rhino.Runtime;
using Rhino.UI;
using RhinoGuire.Core.Settings;
using RhinoGuire.Core.Terrain;
using RhinoGuire.Plugin.Shell;
using RhinoGuire.UI;

namespace RhinoGuire.Plugin;

public class RhinoGuirePlugIn : PlugIn
{
    private FolderMemory? _folders;
    private PluginSettingsStore? _store;

    public RhinoGuirePlugIn()
    {
        Instance = this;
    }

    public static RhinoGuirePlugIn Instance { get; private set; } = null!;

    /// <summary>Per-user settings store over <see cref="PlugIn.Settings"/>.</summary>
    public ISettingsStore Store => _store ??= new PluginSettingsStore(Settings);

    /// <summary>"Last folder used" per action, same keys as the Python tools' <c>_prefs.json</c> (<see cref="FolderKeys"/>).</summary>
    public FolderMemory Folders => _folders ??= new FolderMemory(Store);

    /// <summary>
    /// The last PadGrader / WayGrader result for CutFillReport (replaces <c>sc.sticky["terraintools_last_grade"]</c>).
    /// Session only, like the sticky dictionary.
    /// </summary>
    public LastGradeService LastGrade { get; } = new();

    /// <summary>The look chosen in RGOptions.</summary>
    public UiPreferences UiPreferences => UiPreferences.Load(Store);

    /// <summary>Stores and applies new look preferences (RGOptions).</summary>
    public void SetUiPreferences(UiPreferences prefs)
    {
        prefs.Save(Store);
        SaveSettings();
        SkinSettings.Apply(prefs);
    }

    // Default load time (WhenNeeded): Rhino loads the plug-in the first time one of its commands
    // or panels is used. AtStartup would make every Rhino session that has seen the dev build load
    // it on launch and lock bin\ against rebuilds.

    protected override LoadReturnCode OnLoad(ref string errorMessage)
    {
        try
        {
            ConfigureSkins();
            Panels.RegisterPanel(this, typeof(SpikePanel), "RhinoGuire Spike", SystemIcons.Application);
#if DEBUG
            Panels.RegisterPanel(this, typeof(UI.Gallery.GalleryPanel), "RhinoGuire Gallery", SystemIcons.Application);
#endif
            PanelRegistry.RegisterAll(this);
            return LoadReturnCode.Success;
        }
        catch (Exception ex)
        {
            errorMessage = $"RhinoGuire: failed to load: {ex.Message}";
            return LoadReturnCode.ErrorShowDialog;
        }
    }

    /// <summary>
    /// Hands RhinoGuire.UI the Rhino-specific parts of skinning (dark mode, its change event, the plug-in's own
    /// Skins folder for external skins), then applies the user's stored skin, theme and variants.
    /// </summary>
    private void ConfigureSkins()
    {
        SkinManager.HostDarkMode = () => HostUtils.RunningInDarkMode;
        RhinoApp.AppSettingsChanged += (_, _) => SkinManager.RefreshHostTheme();

        string? pluginDir = Path.GetDirectoryName(typeof(RhinoGuirePlugIn).Assembly.Location);
        if (!string.IsNullOrEmpty(pluginDir))
            SkinManager.AddSearchFolder(Path.Combine(pluginDir, "Skins"));

        SkinSettings.Apply(UiPreferences);
    }
}
