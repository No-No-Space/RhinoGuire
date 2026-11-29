namespace RhinoGuire.Core.Settings;

/// <summary>
/// The keys the Python tools use in <c>_prefs.json</c> for "last folder used" per action
/// (<c>ui/theme.py</c> <c>prefs_get</c> / <c>prefs_set</c>). The plug-in keeps the same names.
/// </summary>
public static class FolderKeys
{
    public const string LinderoExportXlsx = "lindero_export_xlsx";
    public const string LinderoExportPng = "lindero_export_png";
    public const string LinderoConfig = "lindero_config";
    public const string ArrieroExport = "arriero_export";
    public const string ArrieroImport = "arriero_import";
    public const string ChivitoStep1 = "chivito_step1";
    public const string ChivitoStep2 = "chivito_step2";
    public const string ChivitoStep3 = "chivito_step3";
    public const string ChivitoLegendPng = "chivito_legend_png";
    public const string CutFillExportXlsx = "cutfill_export_xlsx";
    public const string CutFillExportPng = "cutfill_export_png";

    /// <summary>Every key used by a Python tool, in a stable order.</summary>
    public static IReadOnlyList<string> All { get; } = new[]
    {
        LinderoExportXlsx, LinderoExportPng, LinderoConfig,
        ArrieroExport, ArrieroImport,
        ChivitoStep1, ChivitoStep2, ChivitoStep3, ChivitoLegendPng,
        CutFillExportXlsx, CutFillExportPng,
    };
}

/// <summary>
/// Port of <c>prefs_get</c> / <c>prefs_set</c>: remembers the folder of the last file
/// chosen for an action.
/// </summary>
public sealed class FolderMemory
{
    private readonly ISettingsStore _store;
    private readonly Func<string, bool> _directoryExists;

    /// <param name="store">Where folders are kept.</param>
    /// <param name="directoryExists">Folder check (default <see cref="Directory.Exists(string)"/>); injectable for tests.</param>
    public FolderMemory(ISettingsStore store, Func<string, bool>? directoryExists = null)
    {
        _store = store;
        _directoryExists = directoryExists ?? Directory.Exists;
    }

    /// <summary>
    /// <c>prefs_get(key, fallback)</c>: the remembered folder for <paramref name="key"/> if it is
    /// set and still exists, else <paramref name="fallback"/>.
    /// </summary>
    public string? Get(string key, string? fallback = null)
    {
        string? folder = _store.GetString(key);
        if (!string.IsNullOrEmpty(folder) && _directoryExists(folder))
            return folder;
        return fallback;
    }

    /// <summary><c>prefs_set(key, file_path)</c>: remembers the folder that holds <paramref name="filePath"/>.</summary>
    public void Remember(string key, string filePath)
    {
        // Python os.path.dirname: "" for a bare file name.
        string folder = Path.GetDirectoryName(filePath) ?? string.Empty;
        _store.SetString(key, folder);
    }
}
