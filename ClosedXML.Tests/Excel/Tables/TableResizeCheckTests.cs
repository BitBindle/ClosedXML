using System;
using System.IO;
using System.Linq;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.Tables;

/// <summary>
/// Tests of the checks that a resize of a table does before its first change.
/// </summary>
[TestFixture]
internal class TableResizeCheckTests
{
    [Test]
    [Issue("267")]
    public void Resize_to_a_range_of_a_different_table_throws_before_the_first_change([Values] bool showTotalsRow, [Values("A1:D2", "A1:E2", "D1:E2", "D2:E4")] string range)
    {
        using var wb = CreateWorkbook(out var ws);
        ws.Range("D1:E2").CreateTable("U");
        var table = ws.Range("A1:B3").CreateTable("T");
        table.ShowTotalsRow = showTotalsRow;

        AssertThrowsWithoutChange(table, range, "is already part of table 'U'");
    }

    [Test]
    [Issue("267")]
    public void Resize_to_a_range_of_the_worksheet_autofilter_throws_before_the_first_change()
    {
        using var wb = CreateWorkbook(out var ws);
        ws.Range("D1:E4").SetAutoFilter();
        var table = ws.Range("A1:B3").CreateTable("T");

        AssertThrowsWithoutChange(table, "A1:D3", "overlaps with the worksheet's autofilter");
    }

    // With fewer rows, a new row moves the cells below the table down. With more rows, the delete of the old totals row moves the
    // cells up to the new totals row.
    [TestCase("B8:C9", "A1:B3")]
    [TestCase("A8:C9", "A1:B3")]
    [TestCase("B7:C9", "A1:A8")]
    [TestCase("B7:B9", "A1:A8")]
    [TestCase("B7:C8", "A1:A9")]
    [Issue("267")]
    public void Resize_that_moves_only_some_cells_of_a_different_table_throws_before_the_first_change(string otherRange, string newRange)
    {
        using var wb = CreateWorkbook(out var ws);
        var table = ws.Range("A1:B4").CreateTable("T");
        table.ShowTotalsRow = true;
        ws.Range(otherRange).CreateTable("U");

        AssertThrowsWithoutChange(table, newRange, "changes only some cells of table 'U'");
    }

    [Test]
    [Issue("267")]
    public void Resize_that_moves_only_some_cells_of_the_worksheet_autofilter_throws_before_the_first_change()
    {
        using var wb = CreateWorkbook(out var ws);
        var table = ws.Range("A1:B4").CreateTable("T");
        table.ShowTotalsRow = true;
        ws.Range("B8:C9").SetAutoFilter();

        AssertThrowsWithoutChange(table, "A1:B3", "changes only some cells of the worksheet's autofilter");
    }

    [TestCase("A8:B9", "A1:B2", "A9:B10", "A1:B3")]
    [TestCase("B8:B9", "A1:B2", "B9:B10", "A1:B3")]
    [TestCase("B7:B8", "A1:A9", "B6:B7")]
    [TestCase("A8:C9", "A1:B7", "A8:C9")]
    [TestCase("D1:E9", "A1:C2", "D1:E9", "A1:C3")]
    [TestCase("D1:E9", "A1:C7", "D1:E9")]
    [Issue("267")]
    public void Resize_keeps_the_cells_of_a_different_table_together(string otherRange, string newRange, string expectedOtherRange, string expectedRange = null)
    {
        using var wb = CreateWorkbook(out var ws);
        var table = ws.Range("A1:B4").CreateTable("T");
        table.ShowTotalsRow = true;
        var other = ws.Range(otherRange).CreateTable("U");
        var otherValues = GetValues(other);

        table.Resize(newRange);

        Assert.AreEqual(expectedRange ?? newRange, table.RangeAddress.ToString());
        Assert.AreEqual(expectedOtherRange, other.RangeAddress.ToString());
        CollectionAssert.AreEqual(otherValues, GetValues(other));
        using var stream = new MemoryStream();
        wb.SaveAs(stream);
        using var loaded = new XLWorkbook(stream);
        CollectionAssert.AreEquivalent(new[] { expectedRange ?? newRange, expectedOtherRange }, loaded.Worksheet(1).Tables.Select(t => t.RangeAddress.ToString()));
    }

    [Test]
    [Issue("267")]
    public void Resize_can_use_the_old_range_of_the_table_and_the_range_of_a_disabled_autofilter()
    {
        using var wb = CreateWorkbook(out var ws);
        ws.Range("D1:E4").SetAutoFilter();
        ws.AutoFilter.Clear();
        ws.AutoFilter.IsEnabled = false;
        var table = ws.Range("A1:B4").CreateTable("T");

        table.Resize("B1:E3");

        Assert.AreEqual("B1:E3", table.RangeAddress.ToString());
    }

    [Test]
    [Issue("267")]
    public void Resize_to_columns_with_equal_header_texts_throws_before_the_first_change([Values] bool showTotalsRow)
    {
        using var wb = CreateWorkbook(out var ws);
        var table = ws.Range("A1:B4").CreateTable("T");
        table.ShowTotalsRow = showTotalsRow;
        ws.Cell("C1").Value = "v1_1";

        var exception = AssertThrowsWithoutChange<ArgumentException>(table, "A1:C3");

        StringAssert.Contains("more than one field name 'v1_1'", exception.Message);
    }

    [TestCase("A1:B1", false)]
    [TestCase("D6:E6", false)]
    [TestCase("A1:B1", true)]
    [TestCase("D5:E5", true)]
    [TestCase("A4:B5", true)]
    [TestCase("D6:E7", true)]
    [Issue("267")]
    public void Resize_to_a_range_without_a_data_row_throws_before_the_first_change(string range, bool showTotalsRow)
    {
        using var wb = CreateWorkbook(out var ws);
        var table = ws.Range("A1:B3").CreateTable("T");
        table.ShowTotalsRow = showTotalsRow;

        var totalsRow = showTotalsRow ? " A range that does not end above the old totals row needs one more row." : "";
        AssertThrowsWithoutChange(table, range, "must have at least 2 rows for the header row and the data." + totalsRow);
    }

    [TestCase("A1:B2", false)]
    [TestCase("A1:B2", true)]
    [Issue("267")]
    public void Resize_to_a_range_with_one_data_row_keeps_the_header_row_and_the_totals_row(string range, bool showTotalsRow)
    {
        using var wb = CreateWorkbook(out var ws);
        var table = ws.Range("A1:B3").CreateTable("T");
        table.ShowTotalsRow = showTotalsRow;

        table.Resize(range);

        Assert.AreEqual(showTotalsRow ? "A1:B3" : "A1:B2", table.RangeAddress.ToString());
        CollectionAssert.AreEqual(new XLCellValue[] { "v1_1", "v1_2", "v2_1", "v2_2" }, GetValues(ws.Range("A1:B2")));
        Assert.AreEqual(showTotalsRow ? "" : "v3_1", ws.Cell("A3").GetString());
        Assert.AreEqual("A2:B2", table.DataRange.RangeAddress.ToString());
    }

    // The delete of the old totals row moves the cells below it up. The new range would then have a different header row.
    [Test]
    [Issue("267")]
    public void Resize_to_a_header_row_that_the_totals_row_moves_throws_before_the_first_change([Values("A6:B8", "A4:B8", "B6:D8")] string range, [Values] bool hasEqualTexts)
    {
        using var wb = CreateWorkbook(out var ws);
        var table = ws.Range("A1:B3").CreateTable("T");
        table.ShowTotalsRow = true;
        if (hasEqualTexts)
            ws.Range("A7:D7").Value = "Same";

        AssertThrowsWithoutChange(table, range, "The header row of the new range can't be below the data rows");
    }

    [TestCase("D6:E8", "v6_4", "v6_5")]
    [TestCase("A3:B8", "v3_1", "v3_2")]
    [Issue("267")]
    public void Resize_uses_the_texts_of_the_given_header_row(string range, string firstName, string secondName)
    {
        using var wb = CreateWorkbook(out var ws);
        var table = ws.Range("A1:B3").CreateTable("T");
        table.ShowTotalsRow = true;

        table.Resize(range);

        Assert.AreEqual(range, table.RangeAddress.ToString());
        CollectionAssert.AreEqual(new[] { firstName, secondName }, table.Fields.Select(field => field.Name));
    }

    [Test]
    [Issue("267")]
    public void Resize_to_a_header_cell_whose_formula_gives_an_existing_name_gives_the_new_field_a_number()
    {
        using var wb = CreateWorkbook(out var ws);
        var table = ws.Range("A1:B4").CreateTable("T");
        ws.Cell("C1").FormulaA1 = "\"v1_\"&1";

        table.Resize("A1:C3");

        // A new table with the same cells gives the same names.
        Assert.AreEqual("A1:C3", table.RangeAddress.ToString());
        CollectionAssert.AreEqual(new[] { "v1_1", "v1_2", "v1_12" }, table.Fields.Select(field => field.Name));
        ws.Tables.Remove("T");
        CollectionAssert.AreEqual(new[] { "v1_1", "v1_2", "v1_12" }, ws.Range("A1:C3").CreateTable("U").Fields.Select(field => field.Name));
    }

    private static void AssertThrowsWithoutChange(IXLTable table, string range, string expectedMessage)
    {
        var exception = AssertThrowsWithoutChange<InvalidOperationException>(table, range);

        StringAssert.Contains(expectedMessage, exception.Message);
    }

    private static TException AssertThrowsWithoutChange<TException>(IXLTable table, string range)
        where TException : Exception
    {
        var ws = table.Worksheet;
        var oldAddresses = ws.Tables.Select(t => t.RangeAddress.ToString()).ToList();
        var oldValues = GetValues(ws.Range("A1:J12"));

        var exception = Assert.Throws<TException>(() => table.Resize(range));

        CollectionAssert.AreEqual(oldAddresses, ws.Tables.Select(t => t.RangeAddress.ToString()));
        CollectionAssert.AreEqual(oldValues, GetValues(ws.Range("A1:J12")));
        CollectionAssert.AreEqual(new[] { "v1_1", "v1_2" }, table.Fields.Select(field => field.Name));
        return exception;
    }

    private static XLCellValue[] GetValues(IXLRangeBase range) => range.Cells().Select(cell => cell.Value).ToArray();

    private static XLWorkbook CreateWorkbook(out IXLWorksheet ws)
    {
        var wb = new XLWorkbook();
        ws = wb.AddWorksheet();
        foreach (var cell in ws.Range("A1:H9").Cells())
            cell.Value = $"v{cell.Address.RowNumber}_{cell.Address.ColumnNumber}";

        return wb;
    }
}
