using RhinoGuire.Core.Settings;

namespace RhinoGuire.Core.Tests.Settings;

public class FolderMemoryTests
{
    [Fact]
    public void Remember_stores_the_folder_of_the_file()
    {
        var store = new MemorySettingsStore();
        var mem = new FolderMemory(store, _ => true);
        mem.Remember(FolderKeys.LinderoExportXlsx, @"C:\work\out\result.xlsx");
        Assert.Equal(@"C:\work\out", store.GetString("lindero_export_xlsx"));
        Assert.Equal(@"C:\work\out", mem.Get(FolderKeys.LinderoExportXlsx));
    }

    [Fact]
    public void Get_returns_fallback_when_unset_or_folder_gone()
    {
        var store = new MemorySettingsStore();
        var mem = new FolderMemory(store, d => d == @"C:\exists");
        Assert.Null(mem.Get(FolderKeys.ArrieroExport));
        Assert.Equal("fb", mem.Get(FolderKeys.ArrieroExport, "fb"));

        store.SetString(FolderKeys.ArrieroExport, @"C:\gone");
        Assert.Equal("fb", mem.Get(FolderKeys.ArrieroExport, "fb"));

        store.SetString(FolderKeys.ArrieroExport, @"C:\exists");
        Assert.Equal(@"C:\exists", mem.Get(FolderKeys.ArrieroExport, "fb"));
    }

    [Fact]
    public void Empty_folder_counts_as_unset()
    {
        var store = new MemorySettingsStore();
        var mem = new FolderMemory(store, _ => true);
        mem.Remember(FolderKeys.ChivitoStep2, "file.xlsx"); // os.path.dirname("file.xlsx") == ""
        Assert.Equal("", store.GetString(FolderKeys.ChivitoStep2));
        Assert.Equal("fb", mem.Get(FolderKeys.ChivitoStep2, "fb"));
    }

    [Fact]
    public void Keys_match_the_python_prefs_json()
    {
        // The keys in _prefs.json and in the prefs_get/prefs_set calls of the Python tools.
        string[] python =
        {
            "lindero_export_xlsx", "lindero_export_png", "lindero_config", "arriero_export", "arriero_import",
            "chivito_step1", "chivito_step2", "chivito_step3", "chivito_legend_png",
            "cutfill_export_xlsx", "cutfill_export_png",
        };
        Assert.Equal(python.OrderBy(s => s), FolderKeys.All.OrderBy(s => s));
    }
}

public class UiPreferencesTests
{
    [Fact]
    public void Defaults_when_nothing_stored()
    {
        var p = UiPreferences.Load(new MemorySettingsStore());
        Assert.Null(p.Skin);
        Assert.Equal(ThemeNames.FollowRhino, p.Theme);
        Assert.Empty(p.Variants);
        Assert.Equal(UiPreferences.Default.Theme, p.Theme);
    }

    [Fact]
    public void Round_trip()
    {
        var store = new MemorySettingsStore();
        var p = new UiPreferences("Forest", ThemeNames.Dark, new[] { "Compact", "NoShadow" });
        p.Save(store);
        Assert.Equal("Forest", store.GetString(UiPreferences.SkinKey));
        Assert.Equal("Dark", store.GetString(UiPreferences.ThemeKey));
        Assert.Equal("Compact,NoShadow", store.GetString(UiPreferences.VariantsKey));

        var q = UiPreferences.Load(store);
        Assert.Equal("Forest", q.Skin);
        Assert.Equal(ThemeNames.Dark, q.Theme);
        Assert.Equal(new[] { "Compact", "NoShadow" }, q.Variants);
    }

    [Fact]
    public void Null_skin_removes_the_key()
    {
        var store = new MemorySettingsStore();
        store.SetString(UiPreferences.SkinKey, "AAJ");
        UiPreferences.Default.Save(store);
        Assert.Null(store.GetString(UiPreferences.SkinKey));
        Assert.Equal("", store.GetString(UiPreferences.VariantsKey));
    }

    [Theory]
    [InlineData("light", "Light")]
    [InlineData(" DARK ", "Dark")]
    [InlineData("followrhino", "FollowRhino")]
    [InlineData("sepia", "FollowRhino")]
    [InlineData(null, "FollowRhino")]
    [InlineData("", "FollowRhino")]
    public void Theme_is_normalised(string? stored, string expected) =>
        Assert.Equal(expected, ThemeNames.Normalize(stored));

    [Theory]
    [InlineData(null, new string[0])]
    [InlineData("", new string[0])]
    [InlineData(" Compact , ,NoShadow", new[] { "Compact", "NoShadow" })]
    [InlineData("Compact,compact,NoShadow", new[] { "Compact", "NoShadow" })]
    public void Variants_parse(string? text, string[] expected) =>
        Assert.Equal(expected, UiPreferences.ParseVariants(text));

    [Fact]
    public void WithVariant_toggles_case_insensitively()
    {
        var p = UiPreferences.Default.WithVariant("Compact", true).WithVariant("NoShadow", true);
        Assert.True(p.HasVariant("compact"));
        p = p.WithVariant("COMPACT", false);
        Assert.Equal(new[] { "NoShadow" }, p.Variants);
    }

    [Fact]
    public void Whitespace_skin_is_unset()
    {
        var store = new MemorySettingsStore();
        store.SetString(UiPreferences.SkinKey, "  ");
        Assert.Null(UiPreferences.Load(store).Skin);
    }
}
