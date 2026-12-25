using System;
using System.Collections.Generic;
using System.Linq;
using ClosedXML.Excel;
using ClosedXML.Tests.Utils;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.Tables;

/// <summary>
/// A transpose moves the cells below and beside its range, so it can also move a table.
/// </summary>
[TestFixture]
internal class TableTransposeTests
{
    private static readonly TestCaseData[] InvalidTransposes = new (string Name, string Range, string Message, Action<IXLWorksheet> Prepare)[]
    {
        ("delete moves a table up over a table", "H6:H8", "table 'Second' would overlap table 'First'", ws =>
        {
            ws.Range("F4:I7").CreateTable("First");
            ws.Range("H9:H10").CreateTable("Second");
        }),
        ("delete moves a table to the left over a table", "F6:H6", "table 'Second' would overlap table 'First'", ws =>
        {
            ws.Range("D4:G8").CreateTable("First");
            ws.Range("I6:J7").CreateTable("Second");
        }),
        ("insert moves a table to the right over a table", "E6:E8", "table 'Second' would overlap table 'First'", ws =>
        {
            ws.Range("G5:H8").CreateTable("First");
            ws.Range("F7:F8").CreateTable("Second");
        }),
        ("table gets wider and overlaps a table", "First", "table 'First' would overlap table 'Second'", ws =>
        {
            ws.Range("E4:F9").CreateTable("First");
            ws.Range("H3:I5").CreateTable("Second");
        }),
        ("delete moves a table over the autofilter", "H6:H8", "table 'Second' would overlap the worksheet's autofilter", ws =>
        {
            ws.Range("F4:I7").SetAutoFilter();
            ws.Range("H9:H10").CreateTable("Second");
        }),
        ("delete moves the autofilter over a table", "H6:H8", "table 'First' would overlap the worksheet's autofilter", ws =>
        {
            ws.Range("F4:I7").CreateTable("First");
            ws.Range("H9:H10").SetAutoFilter();
        }),
        ("autofilter gets wider and overlaps a table", "E4:F9", "table 'First' would overlap the worksheet's autofilter", ws =>
        {
            ws.Range("H3:I5").CreateTable("First");
            ws.Range("E4:F9").SetAutoFilter();
        }),
        ("delete moves an array formula into a table", "H6:H8", "table 'First' would have cells of the array formula or data table in H9:H10", ws =>
        {
            ws.Range("F4:I7").CreateTable("First");
            ws.Range("H9:H10").FormulaArrayA1 = "J9:J10&\"\"";
        }),
        ("delete of the only data row", "H9:H10", "table 'Second' would have no data row", ws => ws.Range("H9:H10").CreateTable("Second")),
        ("delete of all rows", "H8:H10", "table 'Second' would have no data row", ws => ws.Range("H9:H10").CreateTable("Second")),
        ("delete of the only data row and not of the totals row", "H9:H10", "table 'Second' would have no data row", ws =>
        {
            ws.Range("H9:H10").CreateTable("Second").ShowTotalsRow = true;
        }),
        ("delete of the data rows and the totals row", "H9:H11", "table 'Second' would have no data row", ws =>
        {
            ws.Range("H9:H10").CreateTable("Second").ShowTotalsRow = true;
        }),
        ("table with one column", "Second", "table 'Second' would have no data row", ws => ws.Range("H9:H11").CreateTable("Second")),
        ("table with a totals row and two columns", "Second", "table 'Second' would have no data row", ws =>
        {
            ws.Range("G9:H11").CreateTable("Second").ShowTotalsRow = true;
        })
    }.Select(data => new TestCaseData(data.Range, data.Message, data.Prepare).SetArgDisplayNames(data.Name)).ToArray();

    [TestCaseSource(nameof(InvalidTransposes))]
    [Issue("297")]
    public void Transpose_that_gives_an_invalid_table_throws_before_a_change(string range, string message, Action<IXLWorksheet> prepare)
    {
        using var wb = new XLWorkbook();
        var ws = AddCells(wb);
        prepare(ws);
        ws.Range("L13:L14").Merge();
        var state = GetState(ws);

        var exception = Assert.Throws<InvalidOperationException>(() => GetRange(ws, range).Transpose(XLTransposeOptions.MoveCells));

        StringAssert.Contains(message, exception.Message);
        CollectionAssert.AreEqual(state, GetState(ws));
        PackageEditor.Save(wb).Dispose();
    }

    private static readonly TestCaseData[] ValidTransposes = new (string Name, string Range, string Tables, Action<IXLWorksheet> Prepare)[]
    {
        ("table moves with all its cells", "H6:H8", "Second H7:H8", ws => ws.Range("H9:H10").CreateTable("Second")),
        ("two tables move together", "G6:H9", "First G8:G9,Second H8:H9", ws =>
        {
            ws.Range("G10:G11").CreateTable("First");
            ws.Range("H10:H11").CreateTable("Second");
        }),
        ("table loses one data row", "H9:H10", "Second H9:H10", ws => ws.Range("H9:H11").CreateTable("Second")),
        ("table without a header row keeps its data row", "H9:H10", "Second H9:H9", ws =>
        {
            ws.Range("H8:H10").CreateTable("Second").ShowHeaderRow = false;
        }),
        ("table loses its totals row", "H9:H10", "Second H8:H9", ws =>
        {
            ws.Range("H8:H9").CreateTable("Second").ShowTotalsRow = true;
        }),
        ("totals row moves out of the sheet", "H5:I5", "Second H1048575:H1048576", ws =>
        {
            ws.Range("H1048574:H1048575").CreateTable("Second").ShowTotalsRow = true;
        }),
        ("table with two columns", "Second", "Second G9:I10", ws => ws.Range("G9:H11").CreateTable("Second")),
        ("autofilter moves next to a table", "H6:H8", "First F4:G9", ws =>
        {
            ws.Range("F4:G9").CreateTable("First");
            ws.Range("H9:H10").SetAutoFilter();
        }),
        ("array formula moves with the table beside it", "G6:H9", "First G8:G9", ws =>
        {
            ws.Range("G10:G11").CreateTable("First");
            ws.Range("H10:H11").FormulaArrayA1 = "J1:J2&\"\"";
        }),
        ("array formula in one cell moves into a table", "H6:H8", "First F4:I7", ws =>
        {
            ws.Range("F4:I7").CreateTable("First");
            ws.Range("H9").FormulaArrayA1 = "J9&\"\"";
        })
    }.Select(data => new TestCaseData(data.Range, data.Tables, data.Prepare).SetArgDisplayNames(data.Name)).ToArray();

    [TestCaseSource(nameof(ValidTransposes))]
    [Issue("297")]
    public void Transpose_moves_tables_that_stay_valid(string range, string tables, Action<IXLWorksheet> prepare)
    {
        using var wb = new XLWorkbook();
        var ws = AddCells(wb);
        prepare(ws);

        GetRange(ws, range).Transpose(XLTransposeOptions.MoveCells);

        Assert.AreEqual(tables, GetTables(ws));
        using var file = PackageEditor.Save(wb);
        using var loaded = new XLWorkbook(file);
        Assert.AreEqual(tables, GetTables(loaded.Worksheet(1)));
    }

    [Test]
    [Issue("297")]
    public void Transpose_of_a_sheet_with_a_loaded_table_without_data_does_not_throw()
    {
        using var wb = new XLWorkbook();
        AddCells(wb).Range("H9:I10").CreateTable("Second");
        using var file = PackageEditor.Edit(PackageEditor.Save(wb), "xl/tables/table1.xml", table => table.Replace("H9:I10", "H9:I9"));
        using var loaded = new XLWorkbook(file);
        var ws = loaded.Worksheet(1);
        Assert.AreEqual("Second H9:I9", GetTables(ws));

        ws.Range("H5:I7").Transpose(XLTransposeOptions.MoveCells);

        Assert.AreEqual("Second H8:I8", GetTables(ws));
        PackageEditor.Save(loaded).Dispose();
    }

    [Test]
    [Issue("297")]
    public void Transpose_of_a_sheet_with_a_table_that_lost_its_data_rows_does_not_throw()
    {
        using var wb = new XLWorkbook();
        var ws = AddCells(wb);
        ws.Range("H9:I10").CreateTable("Second");
        ws.Row(10).Delete();
        Assert.AreEqual("Second H9:I9", GetTables(ws));

        ws.Range("E3:F5").Transpose(XLTransposeOptions.MoveCells);

        Assert.AreEqual("Second H9:I9", GetTables(ws));
        Assert.AreEqual("F3", ws.Cell("E4").Value);
    }

    private static IXLWorksheet AddCells(XLWorkbook wb)
    {
        var ws = wb.AddWorksheet();
        foreach (var cell in ws.Range("E3:L14").Cells())
            cell.Value = cell.Address.ToString();

        return ws;
    }

    /// <summary>
    /// Get the range of an address or of a table name.
    /// </summary>
    private static IXLRange GetRange(IXLWorksheet ws, string range) => ws.Tables.TryGetTable(range, out var table) ? table : ws.Range(range);

    private static string GetTables(IXLWorksheet ws) => string.Join(",", ws.Tables.OrderBy(table => table.Name).Select(table => $"{table.Name} {table.RangeAddress}"));

    private static List<string> GetState(IXLWorksheet ws)
    {
        return ws.CellsUsed().Select(cell => $"{cell.Address} {cell.FormulaA1} {cell.CachedValue}")
            .Concat(ws.Tables.Select(table => $"{table.Name} {table.RangeAddress} {string.Join(",", table.Fields.Select(field => field.Name))}"))
            .Concat(ws.MergedRanges.Select(range => range.RangeAddress.ToString()))
            .Append(ws.AutoFilter.IsEnabled ? ws.AutoFilter.Range!.RangeAddress.ToString() : "no filter")
            .ToList();
    }
}
