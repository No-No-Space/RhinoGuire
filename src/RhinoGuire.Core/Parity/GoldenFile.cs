using System.Text.Json.Nodes;

namespace RhinoGuire.Core.Parity;

/// <summary>
/// A golden file written by <c>tools/parity/dump_&lt;tool&gt;.py</c>:
/// <c>{"tool", "fixture", "python", "generated", "notes", "cases": {name: value}}</c>.
/// </summary>
public sealed class GoldenFile
{
    private GoldenFile(string path, JsonObject root)
    {
        Path = path;
        Root = root;
        Cases = root["cases"] as JsonObject ?? new JsonObject();
    }

    /// <summary>File the golden was read from.</summary>
    public string Path { get; }

    /// <summary>The whole document.</summary>
    public JsonObject Root { get; }

    /// <summary>Tool key ("lindero", "baquiano" …).</summary>
    public string Tool => (string?)Root["tool"] ?? string.Empty;

    /// <summary>Fixture file name the golden was dumped from (e.g. "lindero_stack.3dm").</summary>
    public string Fixture => (string?)Root["fixture"] ?? string.Empty;

    /// <summary>Named results, one per scenario the dump script ran.</summary>
    public JsonObject Cases { get; }

    /// <summary>Reads a golden file.</summary>
    public static GoldenFile Load(string path)
    {
        var node = JsonNode.Parse(File.ReadAllText(path));
        if (node is not JsonObject root)
            throw new InvalidDataException($"Golden file '{path}' is not a JSON object.");
        return new GoldenFile(path, root);
    }

    /// <summary>
    /// Walks up from <paramref name="startFolder"/> to the first folder that contains
    /// <c>tests/golden</c> and returns that <c>tests/golden</c> folder, or null.
    /// </summary>
    public static string? FindGoldenFolder(string? startFolder)
    {
        var dir = string.IsNullOrEmpty(startFolder) ? null : new DirectoryInfo(startFolder);
        while (dir != null)
        {
            string candidate = System.IO.Path.Combine(dir.FullName, "tests", "golden");
            if (Directory.Exists(candidate)) return candidate;
            dir = dir.Parent;
        }
        return null;
    }
}
