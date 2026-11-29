using System.Globalization;
using ClosedXML.Excel;
using RhinoGuire.Core.Formatting;

namespace RhinoGuire.Engine.Services;

/// <summary>
/// Excel helpers over ClosedXML that mirror the openpyxl calls the Python tools make, so ported code reads
/// like the original: <c>Workbook()</c>, <c>ws.cell(row=, column=, value=)</c>, bold header with a fill,
/// column widths, <c>wb.save()</c>; <c>load_workbook(path).active</c>, <c>iter_rows(min_row=2, values_only=True)</c>,
/// <c>ws.max_row</c>. Rows and columns are 1-based, as in openpyxl.
/// </summary>
/// <remarks>Rhino-free (ClosedXML only), so it is unit-tested in <c>RhinoGuire.Engine.Tests</c>.</remarks>
public static class Excel
{
    /// <summary>openpyxl's default title for the first sheet of a new workbook.</summary>
    public const string DefaultSheetTitle = "Sheet";

    /// <summary><c>Workbook()</c> + <c>ws.title = title</c>: a workbook with one sheet.</summary>
    public static XLWorkbook NewWorkbook(out IXLWorksheet sheet, string title = DefaultSheetTitle)
    {
        var wb = new XLWorkbook();
        sheet = wb.Worksheets.Add(title);
        return wb;
    }

    /// <summary><c>wb.create_sheet(title)</c>.</summary>
    public static IXLWorksheet AddSheet(XLWorkbook wb, string title) => wb.Worksheets.Add(title);

    /// <summary>
    /// <c>ws.cell(row=row, column=column, value=value)</c>: null leaves the cell blank, strings are written as
    /// text (never parsed as numbers or dates), numbers and booleans keep their type.
    /// </summary>
    public static IXLCell SetCell(IXLWorksheet ws, int row, int column, object? value)
    {
        var cell = ws.Cell(row, column);
        cell.Value = value switch
        {
            null => Blank.Value,
            string s => s,
            bool b => b,
            int i => i,
            long l => l,
            double d => d,
            float f => f,
            decimal m => m,
            DateTime dt => dt,
            _ => Convert.ToString(value, CultureInfo.InvariantCulture) ?? string.Empty,
        };
        return cell;
    }

    /// <summary>Writes <paramref name="values"/> left to right from <paramref name="startColumn"/>.</summary>
    public static void WriteRow(IXLWorksheet ws, int row, IEnumerable<object?> values, int startColumn = 1)
    {
        int c = startColumn;
        foreach (var v in values)
            SetCell(ws, row, c++, v);
    }

    /// <summary>
    /// Header row the way the tools style it: <c>Font(bold=True)</c> and a solid fill
    /// (e.g. Chivito's <c>PatternFill("CCCCCC", fill_type="solid")</c>). <paramref name="fillHex"/> is "RRGGBB" or null.
    /// </summary>
    public static void WriteHeader(IXLWorksheet ws, int row, IEnumerable<string> headers, string? fillHex = null, bool bold = true, int startColumn = 1)
    {
        int c = startColumn;
        foreach (string h in headers)
        {
            var cell = SetCell(ws, row, c++, h);
            cell.Style.Font.Bold = bold;
            if (fillHex != null)
                cell.Style.Fill.SetBackgroundColor(XLColor.FromHtml("#" + fillHex.TrimStart('#')));
        }
    }

    /// <summary><c>ws.column_dimensions[letter].width = width</c>.</summary>
    public static void SetColumnWidth(IXLWorksheet ws, int column, double width) => ws.Column(column).Width = width;

    /// <summary>
    /// Chivito's auto width: per column, <c>min(max(len(str(value))) + padding, maxWidth)</c> over the used range.
    /// </summary>
    public static void AutoWidth(IXLWorksheet ws, double maxWidth = 50, int padding = 2)
    {
        var used = ws.RangeUsed();
        if (used is null) return;
        foreach (var col in used.Columns())
        {
            int max = 0;
            foreach (var cell in col.Cells())
                max = Math.Max(max, PyText(Read(cell)).Length);
            ws.Column(col.ColumnNumber()).Width = Math.Min(max + padding, maxWidth);
        }
    }

    /// <summary><c>wb.save(path)</c>; creates the folder if needed.</summary>
    public static void Save(XLWorkbook wb, string path)
    {
        string? folder = Path.GetDirectoryName(Path.GetFullPath(path));
        if (!string.IsNullOrEmpty(folder)) Directory.CreateDirectory(folder);
        wb.SaveAs(path);
    }

    /// <summary>
    /// <c>load_workbook(path).active</c> read into memory (the file is closed again, unlike the Python tools,
    /// which could leave it locked). Values follow openpyxl: blank → null, whole numbers → <see cref="long"/>,
    /// other numbers → <see cref="double"/>, text, booleans, dates.
    /// </summary>
    public static ExcelSheet ReadActiveSheet(string path)
    {
        using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        using var wb = new XLWorkbook(stream);
        var ws = wb.Worksheets.FirstOrDefault(w => w.TabActive) ?? wb.Worksheets.First();
        return ReadSheet(ws);
    }

    /// <summary>Reads one sheet into memory.</summary>
    public static ExcelSheet ReadSheet(IXLWorksheet ws)
    {
        int maxRow = ws.LastRowUsed()?.RowNumber() ?? 0;
        int maxCol = ws.LastColumnUsed()?.ColumnNumber() ?? 0;
        var rows = new List<object?[]>(maxRow);
        for (int r = 1; r <= maxRow; r++)
        {
            var row = new object?[maxCol];
            for (int c = 1; c <= maxCol; c++)
                row[c - 1] = Read(ws.Cell(r, c));
            rows.Add(row);
        }
        return new ExcelSheet(ws.Name, rows, maxCol);
    }

    /// <summary>One cell's value with openpyxl's types.</summary>
    public static object? Read(IXLCell cell)
    {
        var v = cell.Value;
        switch (v.Type)
        {
            case XLDataType.Blank: return null;
            case XLDataType.Boolean: return v.GetBoolean();
            case XLDataType.Text:
                string t = v.GetText();
                return t.Length == 0 ? null : t;
            case XLDataType.Number:
                double d = v.GetNumber();
                if (Math.Abs(d) < 9.007199254740992E15 && Math.Floor(d) == d) return (long)d;
                return d;
            case XLDataType.DateTime: return v.GetDateTime();
            case XLDataType.TimeSpan: return v.GetTimeSpan();
            default: return v.ToString(CultureInfo.InvariantCulture);
        }
    }

    /// <summary>
    /// Python <c>str(value)</c> of a value read from a sheet: "None" for null, "True"/"False", integers without
    /// a decimal point, floats as Python's repr ("2.5", "1e-05").
    /// </summary>
    public static string PyText(object? value) => value switch
    {
        null => "None",
        string s => s,
        bool b => b ? "True" : "False",
        long l => l.ToString(CultureInfo.InvariantCulture),
        int i => i.ToString(CultureInfo.InvariantCulture),
        double d => PyFloat.Repr(d),
        DateTime dt => dt.ToString(dt.TimeOfDay == TimeSpan.Zero ? "yyyy-MM-dd 00:00:00" : "yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture),
        _ => Convert.ToString(value, CultureInfo.InvariantCulture) ?? string.Empty,
    };
}

/// <summary>A sheet read into memory: <see cref="Rows"/>[0] is row 1.</summary>
public sealed class ExcelSheet
{
    public ExcelSheet(string title, IReadOnlyList<object?[]> rows, int maxColumn)
    {
        Title = title;
        Rows = rows;
        MaxColumn = maxColumn;
    }

    public string Title { get; }

    /// <summary>Every row from 1 to <see cref="MaxRow"/>, each <see cref="MaxColumn"/> wide.</summary>
    public IReadOnlyList<object?[]> Rows { get; }

    /// <summary><c>ws.max_row</c> (last row with content).</summary>
    public int MaxRow => Rows.Count;

    /// <summary><c>ws.max_column</c>.</summary>
    public int MaxColumn { get; }

    /// <summary><c>ws.cell(row, column).value</c>; null outside the used range.</summary>
    public object? Cell(int row, int column) =>
        row >= 1 && row <= Rows.Count && column >= 1 && column <= MaxColumn ? Rows[row - 1][column - 1] : null;

    /// <summary><c>ws.iter_rows(min_row=minRow, values_only=True)</c>.</summary>
    public IEnumerable<object?[]> IterRows(int minRow = 1)
    {
        for (int r = Math.Max(minRow, 1); r <= Rows.Count; r++)
            yield return Rows[r - 1];
    }
}
