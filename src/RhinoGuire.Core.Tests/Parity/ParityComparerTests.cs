using System.Text.Json.Nodes;
using RhinoGuire.Core.Parity;

namespace RhinoGuire.Core.Tests.Parity;

public class ToleranceTests
{
    [Theory]
    [InlineData(100.0, 100.0000999, true)]
    [InlineData(100.0, 100.0002, false)]
    [InlineData(0.0, 1e-13, true)]
    [InlineData(0.0, 1e-9, false)]
    [InlineData(-5.0, -5.000004, true)]
    public void Relative_1e6(double e, double a, bool ok) =>
        Assert.Equal(ok, Tolerance.AreaVolume.Accepts(e, a));

    [Fact]
    public void Absolute_and_exact()
    {
        Assert.True(Tolerance.Absolute(0.001).Accepts(10, 10.0009));
        Assert.False(Tolerance.Absolute(0.001).Accepts(10, 10.0011));
        Assert.True(Tolerance.Exact.Accepts(0.1 + 0.2, 0.1 + 0.2));
        Assert.False(Tolerance.Exact.Accepts(0.3, 0.1 + 0.2));
    }

    [Fact]
    public void Non_finite()
    {
        Assert.True(Tolerance.AreaVolume.Accepts(double.PositiveInfinity, double.PositiveInfinity));
        Assert.False(Tolerance.AreaVolume.Accepts(double.PositiveInfinity, 1e300));
        Assert.True(Tolerance.AreaVolume.Accepts(double.NaN, double.NaN));
        Assert.False(Tolerance.AreaVolume.Accepts(double.NaN, 0));
    }

    [Fact]
    public void Rules_first_match_wins_and_globs()
    {
        var rules = new ToleranceRules()
            .Add("cases.*.guid", Tolerance.Ignore)
            .Add("**.z[*]", Tolerance.Absolute(0.01))
            .Add("cases.s1.*", Tolerance.Exact);
        Assert.True(rules.IsIgnored("cases.a.guid"));
        Assert.False(rules.IsIgnored("cases.a.b.guid"));
        Assert.Equal(Tolerance.Absolute(0.01), rules.ForNumber("cases.wrap.mesh.z[12]"));
        Assert.Equal(Tolerance.Exact, rules.ForNumber("cases.s1.total"));
        Assert.Equal(Tolerance.AreaVolume, rules.ForNumber("cases.s1.levels.L1"));
    }
}

public class ParityComparerTests
{
    private static JsonNode J(string json) => JsonNode.Parse(json)!;

    [Fact]
    public void Equal_trees_pass()
    {
        var r = ParityComparer.Compare(J("""{"a":1.5,"b":"x","c":[1,2,{"d":true}],"e":null}"""),
                                       J("""{"a":1.5000001,"b":"x","c":[1,2,{"d":true}],"e":null}"""));
        Assert.True(r.Ok, string.Join("\n", r.FormatLines()));
        Assert.Equal(6, r.Passed);
    }

    [Fact]
    public void Number_outside_tolerance_fails_with_path()
    {
        var r = ParityComparer.Compare(J("""{"lv":{"total":100.0}}"""), J("""{"lv":{"total":100.1}}"""));
        var f = Assert.Single(r.Checks, c => !c.Passed);
        Assert.Equal("lv.total", f.Path);
        Assert.Equal("rel 1E-06", f.Detail);
    }

    [Fact]
    public void Missing_and_extra_keys_fail()
    {
        var r = ParityComparer.Compare(J("""{"a":1,"b":2}"""), J("""{"a":1,"c":3}"""));
        Assert.Equal(2, r.Failed);
        Assert.Contains(r.Checks, c => c.Path == "b" && c.Detail.Contains("missing"));
        Assert.Contains(r.Checks, c => c.Path == "c" && c.Detail.Contains("not in golden"));
    }

    [Fact]
    public void Array_length_mismatch_fails_and_compares_the_common_part()
    {
        var r = ParityComparer.Compare(J("[1,2,3]"), J("[1,2]"));
        Assert.Contains(r.Checks, c => c.Path == ".length" && !c.Passed);
        Assert.Equal(2, r.Passed);
    }

    [Fact]
    public void Strings_and_types_are_exact()
    {
        Assert.False(ParityComparer.Compare(J("\"Level 01\""), J("\"Level 1\"")).Ok);
        Assert.False(ParityComparer.Compare(J("1"), J("\"1\"")).Ok);
        Assert.False(ParityComparer.Compare(J("true"), J("false")).Ok);
        Assert.False(ParityComparer.Compare(J("{}"), J("[]")).Ok);
        Assert.False(ParityComparer.Compare(null, J("0")).Ok);
    }

    [Fact]
    public void Infinity_strings_compare_with_numbers()
    {
        var actual = new JsonObject { ["ratio"] = ParityComparer.Number(double.PositiveInfinity) };
        Assert.True(ParityComparer.Compare(J("""{"ratio":"Infinity"}"""), actual).Ok);
        Assert.False(ParityComparer.Compare(J("""{"ratio":"Infinity"}"""), J("""{"ratio":1e308}""")).Ok);
    }

    [Fact]
    public void Ignored_paths_are_skipped()
    {
        var rules = new ToleranceRules().Add("**.guid", Tolerance.Ignore);
        var r = ParityComparer.Compare(J("""[{"guid":"a","v":1}]"""), J("""[{"guid":"b","v":1}]"""), rules);
        Assert.True(r.Ok);
        Assert.Equal(1, r.Passed);
    }

    [Fact]
    public void Cases_not_produced_are_not_ported_not_failed()
    {
        var golden = J("""{"s1":{"total":5},"s2":{"total":7}}""").AsObject();
        var actual = J("""{"s1":{"total":5}}""").AsObject();
        var r = ParityComparer.CompareCases(golden, actual);
        Assert.True(r.Ok);
        Assert.Equal(new[] { "cases.s2" }, r.NotPorted);
        Assert.Contains(r.FormatLines(), l => l.Contains("SKIP  cases.s2: no engine yet"));
    }

    [Fact]
    public void Partial_cases_list_missing_parts_as_not_ported()
    {
        var golden = J("""{"pad":{"grid":[1,2],"cut":5.0},"way":{"cut":1}}""").AsObject();
        var actual = J("""{"pad":{"cut":5.0}}""").AsObject();
        var r = ParityComparer.CompareCases(golden, actual, partial: true);
        Assert.True(r.Ok);
        Assert.Equal(1, r.Passed);
        Assert.Equal(new[] { "cases.pad.grid", "cases.way" }, r.NotPorted);

        // Without partial the missing part fails.
        Assert.False(ParityComparer.CompareCases(golden, actual).Ok);
    }

    [Fact]
    public void Case_unknown_to_golden_fails()
    {
        var r = ParityComparer.CompareCases(J("{}").AsObject(), J("""{"x":1}""").AsObject());
        Assert.False(r.Ok);
    }

    [Fact]
    public void Golden_folder_is_found_walking_up()
    {
        string root = Path.Combine(Path.GetTempPath(), "rg-golden-" + Guid.NewGuid().ToString("N"));
        string golden = Path.Combine(root, "tests", "golden");
        string deep = Path.Combine(root, "src", "a", "b");
        Directory.CreateDirectory(golden);
        Directory.CreateDirectory(deep);
        try
        {
            Assert.Equal(golden, GoldenFile.FindGoldenFolder(deep));
            File.WriteAllText(Path.Combine(golden, "t.json"), """{"tool":"t","fixture":"f.3dm","cases":{"a":1}}""");
            var g = GoldenFile.Load(Path.Combine(golden, "t.json"));
            Assert.Equal("t", g.Tool);
            Assert.Equal("f.3dm", g.Fixture);
            Assert.Single(g.Cases);
        }
        finally
        {
            Directory.Delete(root, true);
        }
    }
}
