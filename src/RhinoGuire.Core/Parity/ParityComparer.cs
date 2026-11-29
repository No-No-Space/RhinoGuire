using System.Globalization;
using System.Text.Json;
using System.Text.Json.Nodes;

namespace RhinoGuire.Core.Parity;

/// <summary>The outcome of comparing one value.</summary>
/// <param name="Path">Where the value sits, e.g. <c>cases.s2_level01.total</c>.</param>
/// <param name="Passed">True when within tolerance.</param>
/// <param name="Expected">Golden value as text (null when absent).</param>
/// <param name="Actual">Engine value as text (null when absent).</param>
/// <param name="Detail">Tolerance used or why it failed.</param>
public sealed record ParityCheck(string Path, bool Passed, string? Expected, string? Actual, string Detail);

/// <summary>Every value compared for one tool, plus the golden cases no engine produced yet.</summary>
public sealed class ParityReport
{
    public List<ParityCheck> Checks { get; } = new();

    /// <summary>Golden cases the C# engine does not produce yet ("no engine yet").</summary>
    public List<string> NotPorted { get; } = new();

    public int Passed => Checks.Count(c => c.Passed);

    public int Failed => Checks.Count(c => !c.Passed);

    /// <summary>True when nothing failed (cases not yet ported do not count as failures).</summary>
    public bool Ok => Failed == 0;

    /// <summary>Merges another report into this one.</summary>
    public void Add(ParityReport other)
    {
        Checks.AddRange(other.Checks);
        NotPorted.AddRange(other.NotPorted);
    }

    /// <summary>One line per failure (up to <paramref name="maxLines"/>), optionally every pass, then a summary.</summary>
    public IEnumerable<string> FormatLines(int maxLines = 50, bool includePasses = false)
    {
        int shown = 0;
        foreach (var c in Checks)
        {
            if (c.Passed && !includePasses) continue;
            if (shown++ >= maxLines)
            {
                yield return $"  … {Checks.Count(x => includePasses || !x.Passed) - maxLines} more";
                break;
            }
            yield return $"  {(c.Passed ? "PASS" : "FAIL")}  {c.Path}: expected {c.Expected ?? "(missing)"}, got {c.Actual ?? "(missing)"} [{c.Detail}]";
        }
        int skipShown = 0;
        foreach (string n in NotPorted)
        {
            if (skipShown++ >= maxLines)
            {
                yield return $"  … {NotPorted.Count - maxLines} more not ported";
                break;
            }
            yield return $"  SKIP  {n}: no engine yet";
        }
        yield return $"  {Passed} passed, {Failed} failed, {NotPorted.Count} not ported";
    }
}

/// <summary>
/// Compares a JSON tree an engine produced against a golden tree dumped from the Python tools.
/// </summary>
/// <remarks>
/// Objects must have the same keys (missing and unexpected keys both fail), arrays the same length,
/// strings/booleans/nulls must be equal, and numbers are compared with <see cref="ToleranceRules"/>.
/// Non-finite numbers are written by the dump scripts as the strings <c>"Infinity"</c>,
/// <c>"-Infinity"</c> and <c>"NaN"</c> (JSON has no literal for them); either side may use that form.
/// </remarks>
public static class ParityComparer
{
    /// <summary>Compares two whole trees.</summary>
    public static ParityReport Compare(JsonNode? expected, JsonNode? actual, ToleranceRules? rules = null, string path = "")
    {
        var report = new ParityReport();
        Walk(expected, actual, rules ?? new ToleranceRules(), path, report);
        return report;
    }

    /// <summary>
    /// Compares case by case: every key of <paramref name="golden"/> that <paramref name="actual"/>
    /// also has is compared; keys missing from <paramref name="actual"/> are listed as not ported.
    /// </summary>
    /// <param name="partial">
    /// When true, a case that is an object may be produced in part: its top-level keys the engine leaves out are
    /// listed as not ported instead of failing (e.g. a grading case whose volumes are ported before the grids).
    /// </param>
    public static ParityReport CompareCases(JsonObject golden, JsonObject actual, ToleranceRules? rules = null, string path = "cases", bool partial = false)
    {
        rules ??= new ToleranceRules();
        var report = new ParityReport();
        foreach (var (key, value) in golden)
        {
            string p = Join(path, key);
            if (!actual.TryGetPropertyValue(key, out var a))
            {
                report.NotPorted.Add(p);
                continue;
            }
            if (partial && value is JsonObject eo && a is JsonObject ao)
            {
                foreach (var (sub, ev) in eo)
                {
                    string sp = Join(p, sub);
                    if (ao.TryGetPropertyValue(sub, out var av))
                        Walk(ev, av, rules, sp, report);
                    else
                        report.NotPorted.Add(sp);
                }
                foreach (var (sub, av) in ao)
                    if (!eo.ContainsKey(sub))
                        report.Checks.Add(new ParityCheck(Join(p, sub), false, null, Text(av), "not in golden"));
                continue;
            }
            Walk(value, a, rules, p, report);
        }
        foreach (var (key, value) in actual)
            if (!golden.ContainsKey(key))
                report.Checks.Add(new ParityCheck(Join(path, key), false, null, Text(value), "case not in golden"));
        return report;
    }

    private static void Walk(JsonNode? e, JsonNode? a, ToleranceRules rules, string path, ParityReport report)
    {
        if (rules.IsIgnored(path)) return;

        if (TryNumber(e, out double en) && TryNumber(a, out double an))
        {
            var tol = rules.ForNumber(path);
            report.Checks.Add(new ParityCheck(path, tol.Accepts(en, an), Text(e), Text(a), tol.ToString()));
            return;
        }

        switch (e)
        {
            case null:
                report.Checks.Add(new ParityCheck(path, a is null, "null", Text(a), "exact"));
                return;
            case JsonObject eo:
                if (a is not JsonObject ao)
                {
                    report.Checks.Add(new ParityCheck(path, false, "{object}", Text(a), "type mismatch"));
                    return;
                }
                foreach (var (key, ev) in eo)
                {
                    string p = Join(path, key);
                    if (ao.TryGetPropertyValue(key, out var av))
                        Walk(ev, av, rules, p, report);
                    else if (!rules.IsIgnored(p))
                        report.Checks.Add(new ParityCheck(p, false, Text(ev), null, "missing in engine output"));
                }
                foreach (var (key, av) in ao)
                {
                    string p = Join(path, key);
                    if (!eo.ContainsKey(key) && !rules.IsIgnored(p))
                        report.Checks.Add(new ParityCheck(p, false, null, Text(av), "not in golden"));
                }
                return;
            case JsonArray ea:
                if (a is not JsonArray aa)
                {
                    report.Checks.Add(new ParityCheck(path, false, "[array]", Text(a), "type mismatch"));
                    return;
                }
                if (ea.Count != aa.Count)
                    report.Checks.Add(new ParityCheck(path + ".length", false,
                        ea.Count.ToString(CultureInfo.InvariantCulture), aa.Count.ToString(CultureInfo.InvariantCulture), "exact"));
                int n = Math.Min(ea.Count, aa.Count);
                for (int i = 0; i < n; i++)
                    Walk(ea[i], aa[i], rules, $"{path}[{i}]", report);
                return;
            case JsonValue ev:
                bool equal = a is JsonValue av2 && ScalarEquals(ev, av2);
                report.Checks.Add(new ParityCheck(path, equal, Text(e), Text(a), equal ? "exact" : "not equal"));
                return;
        }
    }

    private static bool ScalarEquals(JsonValue e, JsonValue a)
    {
        if (e.TryGetValue(out string? es) && a.TryGetValue(out string? as_))
            return string.Equals(es, as_, StringComparison.Ordinal);
        if (e.TryGetValue(out bool eb) && a.TryGetValue(out bool ab))
            return eb == ab;
        if (e.TryGetValue(out JsonElement ee) && a.TryGetValue(out JsonElement ae))
        {
            if (ee.ValueKind != ae.ValueKind) return false;
            return ee.ValueKind switch
            {
                JsonValueKind.String => ee.GetString() == ae.GetString(),
                JsonValueKind.True or JsonValueKind.False or JsonValueKind.Null => true,
                _ => ee.GetRawText() == ae.GetRawText(),
            };
        }
        return Text(e) == Text(a);
    }

    /// <summary>A number, or one of the strings "Infinity", "-Infinity", "NaN".</summary>
    public static bool TryNumber(JsonNode? node, out double value)
    {
        value = 0;
        if (node is not JsonValue v) return false;
        if (v.TryGetValue(out JsonElement el))
        {
            if (el.ValueKind == JsonValueKind.Number) { value = el.GetDouble(); return true; }
            if (el.ValueKind == JsonValueKind.String) return TryNonFinite(el.GetString(), out value);
            return false;
        }
        if (v.TryGetValue(out double d)) { value = d; return true; }
        if (v.TryGetValue(out float f)) { value = f; return true; }
        if (v.TryGetValue(out long l)) { value = l; return true; }
        if (v.TryGetValue(out int i)) { value = i; return true; }
        if (v.TryGetValue(out decimal m)) { value = (double)m; return true; }
        if (v.TryGetValue(out string? s)) return TryNonFinite(s, out value);
        return false;
    }

    private static bool TryNonFinite(string? s, out double value)
    {
        switch (s)
        {
            case "Infinity": value = double.PositiveInfinity; return true;
            case "-Infinity": value = double.NegativeInfinity; return true;
            case "NaN": value = double.NaN; return true;
            default: value = 0; return false;
        }
    }

    /// <summary>A JSON number node, with non-finite values as the strings the dump scripts use.</summary>
    public static JsonNode Number(double value)
    {
        if (double.IsPositiveInfinity(value)) return JsonValue.Create("Infinity")!;
        if (double.IsNegativeInfinity(value)) return JsonValue.Create("-Infinity")!;
        if (double.IsNaN(value)) return JsonValue.Create("NaN")!;
        return JsonValue.Create(value);
    }

    private static string Join(string path, string key) => path.Length == 0 ? key : path + "." + key;

    private static string Text(JsonNode? node)
    {
        if (node is null) return "null";
        string s = node.ToJsonString();
        return s.Length > 80 ? s.Substring(0, 77) + "..." : s;
    }
}
