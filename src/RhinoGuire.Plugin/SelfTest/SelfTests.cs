#if DEBUG
using System.Text.Json.Nodes;
using Rhino;
using Rhino.DocObjects;
using RhinoGuire.Core.Baquiano;
using RhinoGuire.Core.Lindero;
using RhinoGuire.Core.Parity;
using RhinoGuire.Core.Pregonero;
using RhinoGuire.Core.Terrain;
using RhinoGuire.Engine.Services;

namespace RhinoGuire.Plugin.SelfTest;

/// <summary>
/// One tool's parity check: runs whatever C# exists for the tool on the loaded fixture and returns its results
/// keyed like the golden's cases. Cases it does not return are reported "no engine yet".
/// </summary>
public interface ISelfTest
{
    /// <summary>Tool key, also the golden file name (<c>tests/golden/&lt;tool&gt;.json</c>).</summary>
    string Tool { get; }

    /// <summary>Tolerances for this tool's values (default: PLAN.md's 1e-6 relative for numbers).</summary>
    ToleranceRules Rules { get; }

    /// <summary>True when a case may be ported in part (see <see cref="ParityComparer.CompareCases"/>).</summary>
    bool Partial { get; }

    /// <summary>Runs the engine. <paramref name="golden"/> supplies inputs that live only in the golden (search conditions, grids).</summary>
    JsonObject Run(RhinoDoc doc, GoldenFile golden);
}

/// <summary>The tools the plan lists and what each can check today.</summary>
public static class SelfTests
{
    /// <summary>Every tool with a golden, in PLAN.md order. Tools without a C# engine use <see cref="NoEngine"/>.</summary>
    public static IReadOnlyList<ISelfTest> All { get; } = new ISelfTest[]
    {
        new LinderoSelfTest(),
        new NoEngine("arriero"),
        new NoEngine("chivito"),
        new BaquianoSelfTest(),
        new PregoneroSelfTest(),
        new NoEngine("sebucan"),
        new TerrainToolsSelfTest(),
        new NoEngine("trocha"),
    };

    public static ISelfTest? Find(string tool) =>
        All.FirstOrDefault(t => t.Tool.Equals(tool, StringComparison.OrdinalIgnoreCase));

    /// <summary><c>rs.AllObjects()</c>: normal and locked objects, not hidden, no lights or grips, in table order.</summary>
    internal static IReadOnlyList<RhinoObject> AllObjects(RhinoDoc doc)
    {
        var settings = new ObjectEnumeratorSettings
        {
            IncludeLights = false,
            IncludeGrips = false,
            NormalObjects = true,
            LockedObjects = true,
            HiddenObjects = false,
        };
        return doc.Objects.GetObjectList(settings).ToList();
    }

    internal static JsonArray Strings(IEnumerable<string> items) => new(items.Select(s => (JsonNode?)JsonValue.Create(s)).ToArray());
}

/// <summary>A tool whose engine is not ported yet: every golden case is reported as not ported.</summary>
public sealed class NoEngine : ISelfTest
{
    public NoEngine(string tool) => Tool = tool;

    public string Tool { get; }

    public ToleranceRules Rules { get; } = new();

    public bool Partial => false;

    public JsonObject Run(RhinoDoc doc, GoldenFile golden) => new();
}

/// <summary>Baquiano: the user-text key scan, the "All objects" scope and every search, through Core's <see cref="SearchFilter"/>.</summary>
public sealed class BaquianoSelfTest : ISelfTest
{
    public string Tool => "baquiano";

    public ToleranceRules Rules { get; } = new();

    public bool Partial => false;

    public JsonObject Run(RhinoDoc doc, GoldenFile golden)
    {
        var all = SelfTests.AllObjects(doc);
        var result = new JsonObject
        {
            ["user_text_keys"] = SelfTests.Strings(UserTextService.AllKeys(doc)),
            ["all_objects"] = SelfTests.Strings(all.Select(o => o.Id.ToString())),
        };
        foreach (var (name, node) in golden.Cases)
        {
            if (!name.StartsWith("search|", StringComparison.Ordinal) || node is not JsonObject c) continue;
            var includes = Conditions(c["includes"], false);
            var excludes = Conditions(c["excludes"], true);
            var hits = all.Where(o => SearchFilter.Passes(k => o.Attributes.GetUserString(k), includes, excludes)).Select(o => o.Id.ToString());
            result[name] = new JsonObject
            {
                ["includes"] = JsonNode.Parse(c["includes"]!.ToJsonString()),
                ["excludes"] = JsonNode.Parse(c["excludes"]!.ToJsonString()),
                ["results"] = SelfTests.Strings(hits),
            };
        }
        return result;
    }

    private static IReadOnlyList<SearchCondition> Conditions(JsonNode? list, bool exclude) =>
        (list as JsonArray ?? new JsonArray()).OfType<JsonArray>()
            .Select(a => new SearchCondition((string)a[0]!, (string)a[1]!, ParseMatch((string)a[2]!), exclude))
            .ToList();

    private static MatchType ParseMatch(string key) => MatchTypes.All.First(m => MatchTypes.Key(m) == key);
}

/// <summary>
/// Lindero: the document-side helpers WP-1C ports (layer list, key scan, unit label, child layers) and the layer
/// contract on the real document (Core <see cref="LayerPaths"/> + <see cref="LayerService"/>): partition, dry-run
/// preview, object labels. Footprints, unions and the scenarios are WP-2H-1.
/// </summary>
public sealed class LinderoSelfTest : ISelfTest
{
    private const string Parent = "Building";

    public string Tool => "lindero";

    public ToleranceRules Rules { get; } = new();

    public bool Partial => false;

    public JsonObject Run(RhinoDoc doc, GoldenFile golden)
    {
        var paths = LayerService.FullPaths(doc);
        var (included, ignored) = LayerPaths.Partition(Parent, paths, "_");
        return new JsonObject
        {
            ["layer_names"] = SelfTests.Strings(LayerService.SortedFullPaths(doc)),
            ["user_text_keys"] = SelfTests.Strings(UserTextService.AllKeys(doc)),
            ["unit_label"] = UnitService.AreaUnitLabel(doc),
            ["child_layers"] = SelfTests.Strings(LayerService.ChildLayers(doc, Parent)),
            ["partition"] = new JsonObject
            {
                ["included"] = new JsonArray(included.Select(t => (JsonNode?)SelfTests.Strings(new[] { t.FullPath, t.Level, t.Category })).ToArray()),
                ["ignored"] = SelfTests.Strings(ignored),
            },
            ["preview_hierarchy"] = Preview(doc, paths, "_"),
            ["preview_hierarchy_no_prefix"] = Preview(doc, paths, ""),
            ["labels"] = Labels(doc, "Raum"),
        };
    }

    /// <summary>Port of <c>preview_hierarchy</c>.</summary>
    private static JsonObject Preview(RhinoDoc doc, IReadOnlyList<string> paths, string prefix)
    {
        var (included, ignored) = LayerPaths.Partition(Parent, paths, prefix);
        var tree = new JsonObject();
        int total = 0;
        foreach (var t in included)
        {
            int n = LayerService.ObjectsOnLayer(doc, t.FullPath).Count;
            if (tree[t.Level] is not JsonObject cats)
                tree[t.Level] = cats = new JsonObject();
            cats[t.Category] = (cats[t.Category]?.GetValue<int>() ?? 0) + n;
            total += n;
        }
        return new JsonObject
        {
            ["tree"] = tree,
            ["ignored"] = SelfTests.Strings(ignored),
            ["parent_direct_objects"] = LayerService.ObjectsOnLayer(doc, Parent).Count,
            ["total_objects"] = total,
        };
    }

    /// <summary>Port of <c>_label</c>: user text value, else object name, else the first 8 characters of the id and "…".</summary>
    private static JsonObject Labels(RhinoDoc doc, string key)
    {
        var o = new JsonObject();
        foreach (var obj in doc.Objects)
        {
            string? v = obj.Attributes.GetUserString(key);
            string label = !string.IsNullOrEmpty(v) ? v
                : !string.IsNullOrEmpty(obj.Attributes.Name) ? obj.Attributes.Name
                : obj.Id.ToString().Substring(0, 8) + "…";
            o[obj.Id.ToString()] = label;
        }
        return o;
    }
}

/// <summary>Pregonero: template parsing and leader text (Core <see cref="LeaderTemplate"/>) and the per-object user text read.</summary>
public sealed class PregoneroSelfTest : ISelfTest
{
    private const string LeaderTemplateText = "{Type}: {Name}\n{Floor}";

    public string Tool => "pregonero";

    public ToleranceRules Rules { get; } = new();

    public bool Partial => false;

    public JsonObject Run(RhinoDoc doc, GoldenFile golden)
    {
        var parse = new JsonObject();
        if (golden.Cases["parse_template_keys"] is JsonObject templates)
            foreach (var (template, _) in templates)
                parse[template] = SelfTests.Strings(LeaderTemplate.ParseTemplateKeys(template));

        var userText = new JsonObject();
        var leader = new JsonObject();
        foreach (var obj in doc.Objects)
        {
            userText[obj.Id.ToString()] = new JsonArray(UserTextService.GetAll(obj)
                .Select(kv => (JsonNode?)SelfTests.Strings(new[] { kv.Key, kv.Value })).ToArray());
            leader[obj.Id.ToString()] = LeaderTemplate.BuildLeaderText(LeaderTemplateText, obj.Id);
        }
        return new JsonObject
        {
            ["parse_template_keys"] = parse,
            ["object_user_text"] = userText,
            ["build_leader_text"] = leader,
        };
    }
}

/// <summary>
/// TerrainTools: Core's grid-prism <see cref="Volumes"/> fed with the heightfields the Python graders produced
/// (taken from the golden), compared with Python's <c>cut_fill</c> / <c>per_station</c>, plus the unit label.
/// The graders themselves (grids) are WP-2F; their parts of each case are reported as not ported.
/// </summary>
public sealed class TerrainToolsSelfTest : ISelfTest
{
    public string Tool => "terraintools";

    public ToleranceRules Rules { get; } = new();

    public bool Partial => true;

    public JsonObject Run(RhinoDoc doc, GoldenFile golden)
    {
        var result = new JsonObject { ["unit_label"] = UnitService.ModelUnitLabel(doc) };
        foreach (var (name, node) in golden.Cases)
        {
            if (node is not JsonObject c || c["z_design"] is null) continue;
            var grade = ToGrade(c);
            var kpi = Volumes.CutFill(grade);
            result[name] = new JsonObject
            {
                ["cut_fill"] = CutFillJson(kpi),
                ["per_station"] = new JsonArray(Volumes.PerStation(grade).Select(s => (JsonNode?)new JsonObject
                {
                    ["station"] = s.Station, ["cut_area"] = s.CutArea, ["fill_area"] = s.FillArea,
                    ["cut_volume"] = s.CutVolume, ["fill_volume"] = s.FillVolume,
                    ["cum_cut"] = s.CumCut, ["cum_fill"] = s.CumFill, ["cum_net"] = s.CumNet,
                }).ToArray()),
            };
        }
        return result;
    }

    private static GradeResult ToGrade(JsonObject c)
    {
        int nx = (int)c["nx"]!, ny = (int)c["ny"]!;
        var g = new GradeResult((double)c["x0"]!, (double)c["y0"]!, (double)c["cell"]!, nx, ny, (string?)c["kind"] ?? "pad");
        var zd = c["z_design"]!.AsArray();
        var zt = c["z_terrain"]!.AsArray();
        var mask = c["region_mask"]!.AsArray();
        for (int j = 0; j < ny; j++)
            for (int i = 0; i < nx; i++)
            {
                g.ZDesign[j][i] = Num(zd[j]![i]);
                g.ZTerrain[j][i] = Num(zt[j]![i]);
                g.RegionMask[j][i] = (int)mask[j]![i]! != 0;
            }
        if (c["stations"] is JsonArray stations)
            foreach (var s in stations.OfType<JsonObject>())
                g.Stations.Add(new StationArea((double)s["station"]!, (double)s["cut_area"]!, (double)s["fill_area"]!));
        return g;
    }

    private static double? Num(JsonNode? n) => n is null ? null : ParityComparer.TryNumber(n, out double d) ? d : null;

    private static JsonObject CutFillJson(CutFillSummary k) => new()
    {
        ["cut_volume"] = k.CutVolume, ["fill_volume"] = k.FillVolume, ["net"] = k.Net,
        ["cut_area"] = k.CutArea, ["fill_area"] = k.FillArea, ["region_area"] = k.RegionArea,
        ["balance_ratio"] = ParityComparer.Number(k.BalanceRatio), ["cell_area"] = k.CellArea, ["cell_size"] = k.CellSize,
        ["min_delta"] = k.MinDelta, ["max_delta"] = k.MaxDelta, ["n_cells"] = k.NCells,
        ["grid_nx"] = k.GridNx, ["grid_ny"] = k.GridNy,
        ["depth_histogram"] = new JsonArray(k.DepthHistogram.Select(b => (JsonNode?)new JsonArray(b.Lo, b.Hi, b.Count)).ToArray()),
    };
}
#endif
