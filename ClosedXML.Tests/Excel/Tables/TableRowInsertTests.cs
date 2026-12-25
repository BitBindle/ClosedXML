using System.IO;
using System.Linq;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.Tables;

/// <summary>
/// Tests of the range of a table after an insert of rows or columns through the table.
/// </summary>
[TestFixture]
internal class TableRowInsertTests
{
    [Test]
    [Issue("281")]
    public void New_rows_at_a_data_row_expand_the_table_one_time(
        [Values] bool showHeaderRow, [Values] bool showTotalsRow, [Values] bool insertAbove, [Values(1, 2, 3)] int dataRow, [Values(1, 3)] int count)
    {
        using var wb = CreateTable(showHeaderRow, showTotalsRow, out var table);
        var firstDataRow = table.DataRange.FirstRow().RowNumber();
        var row = table.DataRange.Row(dataRow);

        var newRows = insertAbove ? row.InsertRowsAbove(count) : row.InsertRowsBelow(count);

        AssertNewRows(wb, table, newRows, firstDataRow, insertAbove ? dataRow - 1 : dataRow, count);
    }

    [Test]
    [Issue("281")]
    public void New_rows_at_the_data_range_expand_the_table_one_time(
        [Values] bool showHeaderRow, [Values] bool showTotalsRow, [Values] bool insertAbove, [Values(1, 3)] int count)
    {
        using var wb = CreateTable(showHeaderRow, showTotalsRow, out var table);
        var firstDataRow = table.DataRange.FirstRow().RowNumber();

        var newRows = insertAbove ? table.DataRange.InsertRowsAbove(count) : table.DataRange.InsertRowsBelow(count);

        AssertNewRows(wb, table, newRows, firstDataRow, insertAbove ? 0 : 3, count);
    }

    [Test]
    [Issue("281")]
    public void Column_of_a_field_has_the_new_rows()
    {
        using var wb = CreateTable(showHeaderRow: true, showTotalsRow: false, out var table);
        _ = table.Field(0).Column;

        table.DataRange.FirstRow().InsertRowsAbove(2);

        Assert.AreEqual("B2:B7", table.Field(0).Column.RangeAddress.ToString());
    }

    [Test]
    [Issue("281")]
    public void New_rows_at_a_held_row_do_not_expand_a_table_that_moved_away()
    {
        using var wb = CreateTable(showHeaderRow: true, showTotalsRow: false, out var table);
        var row = table.DataRange.FirstRow();
        table.Worksheet.Row(1).InsertRowsAbove(8);

        row.InsertRowsAbove(1);

        Assert.AreEqual("B11:D14", table.RangeAddress.ToString());
    }

    [TestCase(true, "B2:E5")]
    [TestCase(false, "C2:E5")]
    [Issue("281")]
    public void New_columns_expand_the_table_one_time(bool insertAfter, string expected)
    {
        using var wb = CreateTable(showHeaderRow: true, showTotalsRow: false, out var table);

        _ = insertAfter ? table.InsertColumnsAfter(1) : table.InsertColumnsBefore(1);

        Assert.AreEqual(expected, table.RangeAddress.ToString());
        Assert.AreEqual(insertAfter ? 4 : 3, table.Fields.Count());
    }

    [Test]
    [Issue("281")]
    public void New_columns_at_a_column_expand_the_table_one_time([Values(1, 2, 3)] int column, [Values] bool insertAfter)
    {
        using var wb = CreateTable(showHeaderRow: true, showTotalsRow: false, out var table);
        var expected = (column, insertAfter) switch
        {
            // A new column beside the table is not in the table.
            (1, false) => "C2:E5",
            (3, true) => "B2:D5",
            _ => "B2:E5",
        };

        _ = insertAfter ? table.Column(column).InsertColumnsAfter(1) : table.Column(column).InsertColumnsBefore(1);

        Assert.AreEqual(expected, table.RangeAddress.ToString());
    }

    private static void AssertNewRows(XLWorkbook wb, IXLTable table, IXLTableRows newRows, int firstDataRow, int rowsBefore, int count)
    {
        var expectedValues = Enumerable.Range(0, 3).Select(i => (XLCellValue)$"data {i}").ToList();
        expectedValues.InsertRange(rowsBefore, Enumerable.Repeat<XLCellValue>(Blank.Value, count));
        var firstNewRow = firstDataRow + rowsBefore;
        CollectionAssert.AreEqual(Enumerable.Range(firstNewRow, count), newRows.Select(row => row.RowNumber()));

        using var stream = new MemoryStream();
        wb.SaveAs(stream);
        using var loadedWorkbook = new XLWorkbook(stream);
        foreach (var checkedTable in new[] { table, loadedWorkbook.Worksheet(1).Table("T") })
        {
            Assert.AreEqual($"B{firstDataRow}:D{firstDataRow + 2 + count}", checkedTable.DataRange.RangeAddress.ToString());
            CollectionAssert.AreEqual(expectedValues, checkedTable.DataRange.Column(1).Cells().Select(cell => cell.Value));
            Assert.AreEqual(table.ShowTotalsRow, checkedTable.ShowTotalsRow);
            Assert.AreEqual("Below", checkedTable.LastRow().RowBelow().Cell(1).Value);
        }
    }

    /// <summary>
    /// Creates a table with three data rows in the columns B to D. The header row is row 2.
    /// </summary>
    private static XLWorkbook CreateTable(bool showHeaderRow, bool showTotalsRow, out IXLTable table)
    {
        var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("B6").Value = "Below";
        ws.Cell("B2").InsertData(new[] { "Name" }.Concat(Enumerable.Range(0, 3).Select(i => $"data {i}")));
        table = ws.Range("B2:D5").CreateTable("T");
        table.ShowTotalsRow = showTotalsRow;
        table.ShowHeaderRow = showHeaderRow;
        return wb;
    }
}
