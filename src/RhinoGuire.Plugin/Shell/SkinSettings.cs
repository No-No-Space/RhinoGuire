using RhinoGuire.Core.Settings;
using RhinoGuire.UI;

namespace RhinoGuire.Plugin.Shell;

/// <summary>Maps the stored <see cref="UiPreferences"/> onto <see cref="SkinManager"/>.</summary>
public static class SkinSettings
{
    /// <summary>Stored theme name → <see cref="ThemeMode"/>.</summary>
    public static ThemeMode ToThemeMode(string theme) => ThemeNames.Normalize(theme) switch
    {
        ThemeNames.Light => ThemeMode.Light,
        ThemeNames.Dark => ThemeMode.Dark,
        _ => ThemeMode.FollowRhino,
    };

    /// <summary><see cref="ThemeMode"/> → stored theme name.</summary>
    public static string ToThemeName(ThemeMode mode) => mode switch
    {
        ThemeMode.Light => ThemeNames.Light,
        ThemeMode.Dark => ThemeNames.Dark,
        _ => ThemeNames.FollowRhino,
    };

    /// <summary>
    /// The skin to use: the stored one if it still exists, else the installation's preselected skin
    /// (<c>default.txt</c>), else AAJ.
    /// </summary>
    public static string ResolveSkin(UiPreferences prefs) =>
        prefs.Skin != null && SkinManager.FindSkin(prefs.Skin) is { } s ? s.Name : SkinManager.PreselectedSkinName();

    /// <summary>Applies the preferences: every attached panel re-skins.</summary>
    public static void Apply(UiPreferences prefs) =>
        SkinManager.Configure(ResolveSkin(prefs), ToThemeMode(prefs.Theme), prefs.Variants);
}
