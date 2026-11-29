#if DEBUG
using System.Text.Json;
using System.Text.Json.Nodes;
using System.IO;
using Rhino;
using Rhino.Commands;
using Rhino.Input;
using Rhino.Input.Custom;
using RhinoGuire.Core.Parity;

namespace RhinoGuire.Plugin.SelfTest;

/// <summary>
/// Debug-only parity check (PLAN.md Verification): loads the tool's fixture into the document, runs the C# engine
/// that exists for the tool and compares every value with <c>tests/golden/&lt;tool&gt;.json</c> (dumped from the
/// Python tool by <c>tools/parity/dump_&lt;tool&gt;.py</c>). Cases without a C# engine are reported "no engine yet".
/// </summary>
/// <example>Scripted: <c>_-RGSelfTest Tool=baquiano _Enter</c>, <c>_-RGSelfTest Tool=All Verbose=Yes _Enter</c>.
/// The full report is written to <c>%TEMP%\RhinoGuire\selftest\&lt;tool&gt;.json</c>.</example>
public class RGSelfTestCommand : Command
{
    public override string EnglishName => "RGSelfTest";

    protected override Result RunCommand(RhinoDoc doc, RunMode mode)
    {
        var tools = new List<string> { "All" };
        tools.AddRange(SelfTests.All.Select(t => t.Tool));
        int toolIndex = 0;
        var load = new OptionToggle(true, "No", "Yes");
        var verbose = new OptionToggle(false, "No", "Yes");

        while (true)
        {
            using var go = new GetOption();
            go.SetCommandPrompt("Parity self-test (Enter to run)");
            go.AcceptNothing(true);
            int optTool = go.AddOptionList("Tool", tools, toolIndex);
            go.AddOptionToggle("LoadFixture", ref load);
            go.AddOptionToggle("Verbose", ref verbose);
            var res = go.Get();
            if (res == GetResult.Option)
            {
                if (go.Option().Index == optTool) toolIndex = go.Option().CurrentListOptionIndex;
                continue;
            }
            if (res == GetResult.Nothing) break;
            return Result.Cancel;
        }

        string? goldenFolder = GoldenFile.FindGoldenFolder(Path.GetDirectoryName(typeof(RGSelfTestCommand).Assembly.Location));
        if (goldenFolder is null)
        {
            RhinoApp.WriteLine("RGSelfTest: tests/golden not found above the plug-in folder (run from a repo build).");
            return Result.Failure;
        }
        string fixtures = Path.Combine(Path.GetDirectoryName(goldenFolder)!, "fixtures");

        var selected = toolIndex == 0 ? SelfTests.All : new[] { SelfTests.All[toolIndex - 1] };
        int failed = 0;
        foreach (var test in selected)
        {
            var report = RunOne(doc, test, goldenFolder, fixtures, load.CurrentValue);
            if (report is null) { failed++; continue; }
            foreach (string line in report.FormatLines(maxLines: 40, includePasses: verbose.CurrentValue))
                RhinoApp.WriteLine(line);
            if (!report.Ok) failed++;
        }
        // Success either way: the outcome is in the output (scripted callers lose the output of a failed command).
        RhinoApp.WriteLine(failed == 0 ? "RGSelfTest: OK" : $"RGSelfTest: FAILED ({failed} tool(s))");
        return Result.Success;
    }

    private static ParityReport? RunOne(RhinoDoc doc, ISelfTest test, string goldenFolder, string fixtures, bool loadFixture)
    {
        string goldenPath = Path.Combine(goldenFolder, test.Tool + ".json");
        if (!File.Exists(goldenPath))
        {
            RhinoApp.WriteLine($"RGSelfTest {test.Tool}: no golden ({goldenPath}).");
            return null;
        }
        var golden = GoldenFile.Load(goldenPath);
        RhinoApp.WriteLine($"RGSelfTest {test.Tool}: golden {golden.Cases.Count} cases from {golden.Root["python"]}, fixture {golden.Fixture}");
        try
        {
            if (loadFixture)
                FixtureLoader.Load(doc, Path.Combine(fixtures, golden.Fixture));
            var actual = test.Run(doc, golden);
            var report = ParityComparer.CompareCases(golden.Cases, actual, test.Rules, partial: test.Partial);
            if (actual.Count == 0)
                RhinoApp.WriteLine($"RGSelfTest {test.Tool}: no engine yet.");
            WriteReport(test.Tool, report);
            doc.Modified = false;
            return report;
        }
        catch (Exception ex)
        {
            RhinoApp.WriteLine($"RGSelfTest {test.Tool}: {ex.GetType().Name}: {ex.Message}");
            return null;
        }
    }

    private static void WriteReport(string tool, ParityReport report)
    {
        string dir = Path.Combine(Path.GetTempPath(), "RhinoGuire", "selftest");
        Directory.CreateDirectory(dir);
        var json = new JsonObject
        {
            ["tool"] = tool,
            ["passed"] = report.Passed,
            ["failed"] = report.Failed,
            ["not_ported"] = new JsonArray(report.NotPorted.Select(n => (JsonNode?)JsonValue.Create(n)).ToArray()),
            ["checks"] = new JsonArray(report.Checks.Select(c => (JsonNode?)new JsonObject
            {
                ["path"] = c.Path, ["passed"] = c.Passed, ["expected"] = c.Expected, ["actual"] = c.Actual, ["detail"] = c.Detail,
            }).ToArray()),
        };
        File.WriteAllText(Path.Combine(dir, tool + ".json"), json.ToJsonString(new JsonSerializerOptions { WriteIndented = true }));
    }
}
#endif
