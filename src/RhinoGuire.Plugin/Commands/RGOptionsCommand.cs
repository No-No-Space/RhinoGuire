using System.Text;
using Rhino;
using Rhino.Commands;
using Rhino.Input;
using Rhino.Input.Custom;
using RhinoGuire.Core.Settings;
using RhinoGuire.Plugin.Shell;
using RhinoGuire.UI;

namespace RhinoGuire.Plugin.Commands;

/// <summary>
/// Sets RhinoGuire's look: skin (the embedded AAJ skin plus any external skin found in a Skins folder), theme
/// (Light, Dark, FollowRhino) and AAJ's optional variants (Compact = 32 px controls, Shadow = the primary button's
/// hard shadow). Changes apply to open panels at once; Enter keeps them (stored in the plug-in settings),
/// Esc restores the previous look.
/// </summary>
/// <example>Scripted: <c>_-RGOptions Theme=Dark Compact=On _Enter</c></example>
public class RGOptionsCommand : Command
{
    public override string EnglishName => "RGOptions";

    private static readonly string[] ThemeOptions = { ThemeNames.Light, ThemeNames.Dark, ThemeNames.FollowRhino };

    protected override Result RunCommand(RhinoDoc doc, RunMode mode)
    {
        var plugIn = RhinoGuirePlugIn.Instance;
        var original = plugIn.UiPreferences;
        var prefs = original;
        var skins = SkinManager.DiscoverSkins();

        while (true)
        {
            using var go = new GetOption();
            go.SetCommandPrompt("RhinoGuire look (Enter to keep, Esc to restore)");
            go.AcceptNothing(true);

            string currentSkin = SkinSettings.ResolveSkin(prefs);
            int skinIndex = Math.Max(0, skins.ToList().FindIndex(s => s.Name.Equals(currentSkin, StringComparison.OrdinalIgnoreCase)));
            int themeIndex = Array.IndexOf(ThemeOptions, ThemeNames.Normalize(prefs.Theme));

            int optSkin = go.AddOptionList("Skin", skins.Select(s => OptionValue(s.Name)), skinIndex);
            int optTheme = go.AddOptionList("Theme", ThemeOptions, themeIndex);
            var compact = new OptionToggle(prefs.HasVariant(SkinManager.CompactVariant), "Off", "On");
            var shadow = new OptionToggle(!prefs.HasVariant(NoShadowVariant), "Off", "On");
            go.AddOptionToggle("Compact", ref compact);
            go.AddOptionToggle("Shadow", ref shadow);

            var res = go.Get();
            if (res == GetResult.Option)
            {
                var opt = go.Option();
                if (opt.Index == optSkin)
                    prefs = prefs with { Skin = skins[opt.CurrentListOptionIndex].Name };
                else if (opt.Index == optTheme)
                    prefs = prefs with { Theme = ThemeOptions[opt.CurrentListOptionIndex] };
                prefs = prefs.WithVariant(SkinManager.CompactVariant, compact.CurrentValue)
                             .WithVariant(NoShadowVariant, !shadow.CurrentValue);
                SkinSettings.Apply(prefs);
                continue;
            }
            if (res == GetResult.Nothing)
                break;

            SkinSettings.Apply(original);
            return Result.Cancel;
        }

        plugIn.SetUiPreferences(prefs);
        RhinoApp.WriteLine(Describe(prefs));
        return Result.Success;
    }

    /// <summary>AAJ's variant that removes the primary button's hard shadow (Tokens.NoShadow.xaml).</summary>
    public const string NoShadowVariant = "NoShadow";

    /// <summary>Command-line option values may hold letters, digits and underscores only.</summary>
    internal static string OptionValue(string name)
    {
        var sb = new StringBuilder(name.Length);
        foreach (char c in name)
            sb.Append(char.IsLetterOrDigit(c) ? c : '_');
        string s = sb.ToString();
        return s.Length == 0 || char.IsDigit(s[0]) ? "S" + s : s;
    }

    private static string Describe(UiPreferences p) =>
        $"RhinoGuire look: skin {SkinSettings.ResolveSkin(p)}{(p.Skin is null ? " (installation default)" : "")}, " +
        $"theme {ThemeNames.Normalize(p.Theme)}, compact {(p.HasVariant(SkinManager.CompactVariant) ? "on" : "off")}, " +
        $"shadow {(p.HasVariant(NoShadowVariant) ? "off" : "on")}.";
}
