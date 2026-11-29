namespace RhinoGuire.Core.Settings;

/// <summary>Theme setting names as stored (the UI maps them onto <c>RhinoGuire.UI.ThemeMode</c>).</summary>
public static class ThemeNames
{
    public const string Light = "Light";
    public const string Dark = "Dark";
    public const string FollowRhino = "FollowRhino";

    public static IReadOnlyList<string> All { get; } = new[] { Light, Dark, FollowRhino };

    /// <summary>The canonical name for <paramref name="value"/> (case-insensitive); anything unknown is <see cref="FollowRhino"/>.</summary>
    public static string Normalize(string? value)
    {
        string v = (value ?? string.Empty).Trim();
        foreach (string name in All)
            if (string.Equals(name, v, StringComparison.OrdinalIgnoreCase))
                return name;
        return FollowRhino;
    }
}

/// <summary>
/// The look a user chose in <c>RGOptions</c>: skin, theme and skin variants.
/// </summary>
/// <param name="Skin">Skin name, or null when the user never chose one (the installation's preselected skin applies).</param>
/// <param name="Theme">One of <see cref="ThemeNames"/>.</param>
/// <param name="Variants">Variant names (e.g. <c>Compact</c>, <c>NoShadow</c>), without duplicates, in order.</param>
public sealed record UiPreferences(string? Skin, string Theme, IReadOnlyList<string> Variants)
{
    public const string SkinKey = "ui_skin";
    public const string ThemeKey = "ui_theme";
    public const string VariantsKey = "ui_variants";

    /// <summary>Gate 1A defaults: skin chosen by the installation, follow Rhino, no variants (40 px controls with shadow).</summary>
    public static UiPreferences Default { get; } = new(null, ThemeNames.FollowRhino, Array.Empty<string>());

    /// <summary>Reads the preferences; missing or malformed values fall back to <see cref="Default"/>.</summary>
    public static UiPreferences Load(ISettingsStore store)
    {
        string? skin = store.GetString(SkinKey);
        if (string.IsNullOrWhiteSpace(skin)) skin = null;
        else skin = skin.Trim();
        return new UiPreferences(skin, ThemeNames.Normalize(store.GetString(ThemeKey)), ParseVariants(store.GetString(VariantsKey)));
    }

    /// <summary>Writes the preferences.</summary>
    public void Save(ISettingsStore store)
    {
        store.SetString(SkinKey, Skin);
        store.SetString(ThemeKey, ThemeNames.Normalize(Theme));
        store.SetString(VariantsKey, FormatVariants(Variants));
    }

    /// <summary>True when <paramref name="variant"/> is selected (case-insensitive).</summary>
    public bool HasVariant(string variant) => Variants.Contains(variant, StringComparer.OrdinalIgnoreCase);

    /// <summary>A copy with <paramref name="variant"/> switched on or off (order of the others kept).</summary>
    public UiPreferences WithVariant(string variant, bool on)
    {
        var list = Variants.Where(v => !string.Equals(v, variant, StringComparison.OrdinalIgnoreCase)).ToList();
        if (on) list.Add(variant);
        return this with { Variants = list };
    }

    /// <summary>"Compact, NoShadow" → [Compact, NoShadow]: comma separated, trimmed, empty and duplicate entries dropped.</summary>
    public static IReadOnlyList<string> ParseVariants(string? text)
    {
        var list = new List<string>();
        foreach (string part in (text ?? string.Empty).Split(','))
        {
            string v = part.Trim();
            if (v.Length > 0 && !list.Contains(v, StringComparer.OrdinalIgnoreCase))
                list.Add(v);
        }
        return list;
    }

    /// <summary>The stored form of a variant list.</summary>
    public static string FormatVariants(IEnumerable<string> variants) => string.Join(",", ParseVariants(string.Join(",", variants)));
}
