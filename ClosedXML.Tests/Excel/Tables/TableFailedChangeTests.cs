using System;
using System.Collections.Generic;
using System.Linq;
using ClosedXML.Excel;
using ClosedXML.Tests.Utils;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.Tables;

/// <summary>
/// Tests for changes of a table that throw. After the exception, the table and the cells must have the state before the change.
/// </summary>
[TestFixture]
public class TableFailedChangeTests
{
    private static readonly string TooLongText = new('x', 32768);

    private static readonly TestCaseData[] FailedChanges =
    [
        Change("Label that is too long", table => table.Field("A").TotalsRowLabel = TooLongText),
        Change("A1 formula", table => table.Field("B").TotalsRowFormulaA1 = "SUM("),
        Change("R1C1 formula", table => table.Field("B").TotalsRowFormulaR1C1 = "SUM("),
        Change("R1C1 formula outside the sheet", table => table.Field("B").TotalsRowFormulaR1C1 = "SUM(R[-9999999]C)"),
        Change("Unknown function", table => table.Field("B").TotalsRowFunction = (XLTotalsRowFunction)99),
        Change("Field name that is too long", table => table.Field("A").Name = TooLongText),
        Change("Field name of a different field", table => table.Field("A").Name = "B"),
        Change("Copy to the same sheet", table => table.CopyTo(table.Worksheet)),
        Change("Hide of a part of an array formula", table =>
        {
            var ws = table.Worksheet;
            ws.Range("A8:D9").FormulaArrayA1 = "1+1";
            table.ShowTotalsRow = false;
        }),
    ];

    private static TestCaseData Change(string name, Action<IXLTable> change) => new TestCaseData(change).SetArgDisplayNames(name);

    [TestCaseSource(nameof(FailedChanges))]
    [Issue("230")]
    public void Change_that_throws_keeps_the_table_and_the_cells(Action<IXLTable> change)
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb);
        table.Field("A").TotalsRowFunction = XLTotalsRowFunction.Sum;
        table.Field("B").TotalsRowLabel = "label";
        table.Field("C").TotalsRowFormulaA1 = "MAX(T[C])";
        wb.RecalculateAllFormulas();

        AssertKeepsState(table, change);
    }

    [Test]
    [Issue("230")]
    public void Removed_table_keeps_its_state_when_its_header_cells_have_equal_texts([Values("append", "replace", "copy", "totals row", "removed totals row")] string change)
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb).SetShowTotalsRow(change == "removed totals row");
        var otherSheet = wb.AddWorksheet("Other");
        table.Worksheet.Tables.Remove("T");
        table.Worksheet.Cell("B1").Value = "A";

        // A new range makes the table read its header row again. The delete of the totals row also gives it a new range.
        if (change != "removed totals row")
            ((XLTable)table).ExpandTableRows(1);

        // The read of the fields throws, so the test compares only the table and the cells.
        AssertKeepsState(table, readFields: false, change: change switch
        {
            "append" => t => t.AppendData(new[] { new object[] { 1 }, [2] }),
            "replace" => t => t.ReplaceData(new[] { new object[] { 1 } }),
            "copy" => t => t.CopyTo(otherSheet),
            "totals row" => t => t.ShowTotalsRow = true,
            _ => t => t.ShowTotalsRow = false,
        });
    }

    [Test]
    [Issue("230")]
    public void Formula_that_the_parser_cannot_read_stops_the_change_before_its_start([Values("append", "replace", "copy")] string change)
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb).SetShowTotalsRow(false);
        var otherSheet = wb.AddWorksheet("Other");
        table.Worksheet.Cell("C4").FormulaA1 = "SUM(";

        AssertKeepsState(table, change switch
        {
            "append" => t => t.AppendData(new[] { new object[] { 1 } }, propagateExtraColumns: true),
            "replace" => t => t.ReplaceData(new[] { new object[] { 1 }, [2], [3], [4] }, propagateExtraColumns: true),
            _ => t => t.CopyTo(otherSheet),
        });
    }

    [Test]
    [Issue("230")]
    public void Replace_without_new_rows_accepts_a_formula_that_the_parser_cannot_read([Values(1, 2, 3)] int rowCount, [Values] bool isTyped)
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb).SetShowTotalsRow(false);
        table.Worksheet.Cell("C4").FormulaA1 = "SUM(";
        var data = Enumerable.Range(10, rowCount).Select(value => new object[] { value }).ToArray();

        if (isTyped)
            table.ReplaceData(data, propagateExtraColumns: true);
        else
            table.ReplaceData((System.Collections.IEnumerable)data, propagateExtraColumns: true);

        Assert.AreEqual(rowCount, table.DataRange!.RowCount());
        CollectionAssert.AreEqual(Enumerable.Range(10, rowCount), table.Field("A").DataCells.Select(cell => cell.GetValue<int>()));
    }

    [Test]
    [Issue("230")]
    public void Merged_totals_cell_does_not_get_the_formula([Values("SUM(", "SUM(A1)")] string formula, [Values] bool isR1C1)
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb);
        table.Worksheet.Range("A5:B5").Merge();
        wb.RecalculateAllFormulas();
        var field = table.Field("B");
        if (isR1C1)
            field.TotalsRowFormulaR1C1 = formula;
        else
            field.TotalsRowFormulaA1 = formula;

        Assert.AreEqual((XLTotalsRowFunction.None, false), (field.TotalsRowFunction, field.TotalsCell!.HasFormula));
    }

    [Test]
    [Issue("230")]
    public void Field_of_a_table_without_cells_keeps_its_name([Values] bool showHeaderRow)
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb);
        var field = table.Field("A");
        field.TotalsRowFunction = XLTotalsRowFunction.Sum;
        table.ShowHeaderRow = showHeaderRow;
        table.Worksheet.Columns(1, 3).Delete();
        Assert.False(table.RangeAddress.IsValid);

        Assert.Catch(() => field.Name = "New");
        Assert.AreEqual("A", ((XLTableField)field).LastReadName);
    }

    [Test]
    [Issue("230")]
    public void Field_of_a_table_without_cells_gets_only_a_function_without_a_cell([Values] XLTotalsRowFunction function)
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb);
        var field = table.Field("A");
        field.TotalsRowFunction = XLTotalsRowFunction.Sum;
        table.Worksheet.Columns(1, 3).Delete();

        // Only the formula of a function needs the totals cell.
        var needsCell = function is not (XLTotalsRowFunction.None or XLTotalsRowFunction.Custom);
        Assert.That(() => field.TotalsRowFunction = function, needsCell ? Throws.Exception : Throws.Nothing);
        Assert.AreEqual(needsCell ? XLTotalsRowFunction.Sum : function, field.TotalsRowFunction);
    }

    [Test]
    [Issue("230")]
    public void Field_of_a_table_without_cells_gets_a_name_that_needs_no_cell()
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb).SetShowHeaderRow(false);
        table.Worksheet.Columns(1, 3).Delete();

        table.Field(0).Name = "New";
        Assert.AreEqual("New", table.Field(0).Name);
    }

    [Test]
    [Issue("230")]
    public void Resize_calculates_the_new_header_row_only_before_its_first_change()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("S");
        var table = ws.Cell("A1").InsertData(new object[] { ("A", "B"), (1, 2), (3, 4), (5, 6) }).CreateTable("T");
        ws.Cell("A2").Clear();
        ws.Cell("B2").FormulaA1 = "A2&\"x\"";

        // The name of the empty cell changes the result of the formula in the next cell.
        table.Resize("A2:B4");
        CollectionAssert.AreEqual(new[] { "Column1", "x" }, table.Fields.Select(field => ((XLTableField)field).LastReadName));
        Assert.AreEqual((XLCellValue)"Column1x", ws.Cell("B2").Value);
        CollectionAssert.AreEqual(new[] { "Column1", "Column1x" }, table.Fields.Select(field => field.Name));
    }

    [Test]
    [Issue("230")]
    public void Empty_formula_removes_the_total([Values("", null)] string formula, [Values] bool isR1C1, [Values] bool isCalculated)
    {
        using var wb = new XLWorkbook();
        var field = CreateTable(wb).Field("A");
        field.TotalsRowFunction = XLTotalsRowFunction.Sum;
        if (isCalculated)
            wb.RecalculateAllFormulas();

        if (isR1C1)
            field.TotalsRowFormulaR1C1 = formula!;
        else
            field.TotalsRowFormulaA1 = formula!;

        Assert.AreEqual((XLTotalsRowFunction.None, true, true), (field.TotalsRowFunction, field.TotalsCell!.IsEmpty(), string.IsNullOrEmpty(field.TotalsRowLabel)));
    }

    [Test]
    public void Totals_row_can_be_hidden_when_the_table_lost_all_cells([Values("none", "function", "custom formula")] string total)
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb);
        if (total == "function")
            table.Field("B").TotalsRowFunction = XLTotalsRowFunction.Sum;
        else if (total == "custom formula")
            table.Field("B").TotalsRowFormulaA1 = "MAX(T[B])";

        table.SetShowHeaderRow(false);
        table.Worksheet.Columns(1, 3).Delete();

        table.ShowTotalsRow = false;

        Assert.False(table.ShowTotalsRow);
    }

    private static void AssertKeepsState(IXLTable table, Action<IXLTable> change, bool readFields = true)
    {
        // The case of the array formula makes its precondition in the change, so the formula is not a part of the state.
        var before = GetState(table, readFields);
        Assert.Catch(() => change(table));
        CollectionAssert.AreEqual(before, GetState(table, readFields));
    }

    private static List<string> GetState(IXLTable table, bool readFields)
    {
        var fields = (readFields ? table.Fields : []).Cast<XLTableField>().Select(f => $"{f.LastReadName} {f.TotalsRowFunction} {f.TotalsRowLabel} {f.HiddenTotalsRowFormula}");
        var cells = table.Worksheet.Workbook.Worksheets
            .SelectMany(ws => ws.CellsUsed(cell => !cell.HasArrayFormula))
            .Select(cell => $"{cell} {cell.FormulaA1} {cell.CachedValue}");
        return [$"{table.Name} {table.RangeAddress} {table.ShowHeaderRow} {table.ShowTotalsRow} {table.Worksheet.Workbook.Worksheets.Sum(ws => ws.Tables.Count())}", .. fields, .. cells];
    }

    /// <summary>
    /// Create the table A1:C5 with a totals row.
    /// </summary>
    private static IXLTable CreateTable(XLWorkbook wb)
    {
        return wb.AddWorksheet("S").Cell("A1").InsertData(new object[] { ("A", "B", "C"), (1, 2, 3), (4, 5, 6), (7, 8, 9) }).CreateTable("T").SetShowTotalsRow();
    }
}
