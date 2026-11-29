using ClosedXML.Excel;
using RhinoGuire.Engine.Services;

namespace RhinoGuire.Engine.Tests;

public sealed class ExcelTests : IDisposable
{
    private readonly string _dir = Path.Combine(Path.GetTempPath(), "rg-excel-" + Guid.NewGuid().ToString("N"));

    public void Dispose()
    {
        if (Directory.Exists(_dir)) Directory.Delete(_dir, true);
    }

    [Fact]
    public void Round_trip_keeps_openpyxl_types()
    {
        string path = Path.Combine(_dir, "sub", "data.xlsx");
        using (var wb = Excel.NewWorkbook(out var ws, "Rhino Object Data"))
        {
            Excel.WriteHeader(ws, 1, new[] { "GUID", "Area", "Ñame" }, fillHex: "CCCCCC");
            Excel.WriteRow(ws, 2, new object?[] { "a1", 12, "Büro" });
            Excel.WriteRow(ws, 3, new object?[] { "a2", 2.5, null });
            Excel.SetCell(ws, 4, 1, "0012");   // text that looks like a number stays text
            Excel.SetCell(ws, 4, 2, true);
            Excel.Save(wb, path);
        }

        var sheet = Excel.ReadActiveSheet(path);
        Assert.Equal("Rhino Object Data", sheet.Title);
        Assert.Equal(4, sheet.MaxRow);
        Assert.Equal(3, sheet.MaxColumn);
        Assert.Equal("GUID", sheet.Cell(1, 1));
        Assert.Equal(12L, sheet.Cell(2, 2));
        Assert.Equal(2.5, sheet.Cell(3, 2));
        Assert.Null(sheet.Cell(3, 3));
        Assert.Equal("0012", sheet.Cell(4, 1));
        Assert.Equal(true, sheet.Cell(4, 2));
        Assert.Equal("Büro", sheet.Cell(2, 3));
        Assert.Null(sheet.Cell(99, 1));
        Assert.Equal(new object?[] { "a2", 2.5, null }, sheet.IterRows(3).First());
        Assert.Equal(2, sheet.IterRows(3).Count());
    }

    [Fact]
    public void Header_is_bold_with_fill()
    {
        using var wb = Excel.NewWorkbook(out var ws);
        Assert.Equal(Excel.DefaultSheetTitle, ws.Name);
        Excel.WriteHeader(ws, 1, new[] { "Key", "Value" }, fillHex: "CCCCCC");
        Assert.True(ws.Cell(1, 1).Style.Font.Bold);
        Assert.Equal(XLColor.FromHtml("#CCCCCC"), ws.Cell(1, 2).Style.Fill.BackgroundColor);
    }

    [Fact]
    public void AutoWidth_follows_chivito()
    {
        using var wb = Excel.NewWorkbook(out var ws);
        Excel.WriteRow(ws, 1, new object?[] { "Key", new string('x', 80) });
        Excel.WriteRow(ws, 2, new object?[] { "Longer key", 3 });
        Excel.AutoWidth(ws);
        Assert.Equal(12, ws.Column(1).Width);   // len("Longer key") + 2
        Assert.Equal(50, ws.Column(2).Width);   // capped
    }

    [Theory]
    [InlineData(null, "None")]
    [InlineData("abc", "abc")]
    [InlineData(true, "True")]
    [InlineData(5L, "5")]
    [InlineData(2.5, "2.5")]
    [InlineData(1e-05, "1e-05")]
    public void PyText_matches_python_str(object? value, string expected) =>
        Assert.Equal(expected, Excel.PyText(value));

    [Fact]
    public void Read_does_not_lock_the_file()
    {
        string path = Path.Combine(_dir, "lock.xlsx");
        using (var wb = Excel.NewWorkbook(out var ws))
        {
            Excel.SetCell(ws, 1, 1, "x");
            Excel.Save(wb, path);
        }
        Excel.ReadActiveSheet(path);
        File.Delete(path);
        Assert.False(File.Exists(path));
    }
}
