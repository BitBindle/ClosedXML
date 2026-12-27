using System;
using System.IO;
using System.Linq;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.Tables;

/// <summary>
/// Tests of the delete of a field whose header cell has a different text than the field.
/// </summary>
[TestFixture]
internal class TableFieldDeleteTests
{
    [Test]
    [Issue("282")]
    public void Delete_of_the_only_field_after_a_copy_to_its_header_cell_removes_the_table([Values] bool readFields)
    {
        using var wb = CreateWorkbook(out var ws);
        var table = ws.Range("C2:C9").CreateTable("T");
        table.Column(1).InsertColumnsBefore(1);
        if (readFields)
            Assert.AreEqual("v2_3", table.Fields.Single().Name);

        ws.Range("G2:G2").CopyTo(ws.Cell("D2"));

        table.Field(0).Delete();

        Assert.IsFalse(ws.Tables.Any());
        Assert.AreEqual("v3_4", ws.Cell("D3").Value);
        Assert.DoesNotThrow(() => wb.SaveAs(new MemoryStream()));
    }

    [Test]
    [Issue("282")]
    public void Delete_of_a_field_after_a_copy_to_the_header_row_keeps_the_other_fields([Values] bool deleteColumn)
    {
        using var wb = CreateWorkbook(out var ws);
        ws.Cell("J4").Value = "v4_10";
        var table = ws.Range("D4:H8").CreateTable("T");
        wb.SaveAs(new MemoryStream());
        ws.Range("F4:J4").CopyTo(ws.Cell("D4"));

        if (deleteColumn)
            table.Column(5).Delete();
        else
            table.Field(4).Delete();

        AssertTable(wb, table, "D4:G8", "v4_6", "v4_7", "v4_8", "v4_9");
    }

    [Test]
    [Issue("282")]
    public void Delete_of_a_field_of_a_table_without_a_header_row_does_not_read_its_first_data_cell([Values(0, 1, 2)] int index, [Values] bool deleteColumn, [Values] bool readColumn)
    {
        using var wb = CreateWorkbook(out var ws);
        var table = ws.Range("B2:D5").CreateTable("T");
        table.ShowHeaderRow = false;
        ws.Cell(3, 2 + index).Value = 7;
        if (readColumn)
            _ = table.Column(index + 1);

        if (deleteColumn)
            table.Column(index + 1).Delete();
        else
            table.Field(index).Delete();

        AssertTable(wb, table, "B3:C5", new[] { "v2_2", "v2_3", "v2_4" }.Where((_, i) => i != index).ToArray());
    }

    [Test]
    [Issue("282")]
    public void Delete_of_a_held_column_removes_the_field_after_the_table_got_new_rows([Values] bool showTotalsRow)
    {
        using var wb = CreateWorkbook(out var ws);
        ws.Range("B6:H9").Clear();
        var table = ws.Range("B2:D5").CreateTable("T");
        var column = table.Column(2);
        table.AppendData(new[] { new[] { "a", "b", "c" }, new[] { "d", "e", "f" } });
        table.ShowTotalsRow = showTotalsRow;

        column.Delete();

        AssertTable(wb, table, showTotalsRow ? "B2:C8" : "B2:C7", "v2_2", "v2_4");
        CollectionAssert.AreEqual(new XLCellValue[] { "v3_4", "v4_4", "v5_4", "c", "f" }, table.Field(1).DataCells.Select(cell => cell.Value));
    }

    [Test]
    [Issue("282")]
    public void Delete_of_a_held_column_deletes_only_its_cells_after_the_table_lost_the_column()
    {
        using var wb = CreateWorkbook(out var ws);
        var table = ws.Range("B2:D5").CreateTable("T");
        var column = table.Column(3);
        table.Resize("B2:C5");

        column.Delete();

        AssertTable(wb, table, "B2:C5", "v2_2", "v2_3");
        Assert.AreEqual("v2_5", ws.Cell("D2").Value);
        Assert.AreEqual("v6_4", ws.Cell("D6").Value);
    }

    [TestCase(false)]
    [TestCase(true)]
    [Issue("282")]
    public void Delete_of_a_column_range_with_a_new_column_removes_both_fields(bool insertBefore)
    {
        using var wb = CreateWorkbook(out var ws);
        var table = ws.Range("B2:E5").CreateTable("T");
        var column = table.Column(2);
        _ = insertBefore ? column.InsertColumnsBefore(1, expandRange: true) : column.InsertColumnsAfter(1);
        Assert.AreEqual("C2:D5", column.RangeAddress.ToString());

        column.Delete();

        AssertTable(wb, table, "B2:D5", "v2_2", "v2_4", "v2_5");
    }

    [Test]
    [Issue("282")]
    public void Delete_of_columns_removes_their_fields_from_a_table_that_is_not_in_the_sheet()
    {
        using var wb = CreateWorkbook(out var ws);
        var table = ws.Range("B2:E5").AsTable();

        table.Columns("2-3").Delete();

        Assert.AreEqual("B2:C5", table.RangeAddress.ToString());
        CollectionAssert.AreEqual(new[] { "v2_2", "v2_5" }, table.Fields.Select(field => field.Name));
    }

    [Test]
    [Issue("282")]
    public void Delete_of_a_field_keeps_the_totals_of_the_other_fields()
    {
        using var wb = CreateWorkbook(out var ws);
        var table = ws.Range("D4:G8").CreateTable("T");
        table.ShowTotalsRow = true;
        table.Field(0).TotalsRowLabel = "Total";
        table.Field(3).TotalsRowFunction = XLTotalsRowFunction.Count;

        table.Field(1).Delete();

        AssertTable(wb, table, "D4:F9", "v4_4", "v4_6", "v4_7");
        Assert.AreEqual("Total", table.Field(0).TotalsRowLabel);
        Assert.AreEqual(XLTotalsRowFunction.Count, table.Field(2).TotalsRowFunction);
        Assert.AreEqual("SUBTOTAL(103,[v4_7])", ws.Cell("F9").FormulaA1);
        Assert.AreEqual(4, ws.Cell("F9").Value);
    }

    [Test]
    [Issue("282")]
    public void Delete_of_a_field_that_splits_an_array_formula_throws_before_the_first_change([Values] bool deleteColumn)
    {
        using var wb = CreateWorkbook(out var ws);
        var table = ws.Range("B2:D5").CreateTable("T");
        ws.Range("G4:G6").FormulaArrayA1 = "A4:A6";

        Assert.Throws<InvalidOperationException>(deleteColumn ? () => table.Column(2).Delete() : () => table.Field(1).Delete());

        AssertTable(wb, table, "B2:D5", "v2_2", "v2_3", "v2_4");
    }

    [Test]
    [Issue("282")]
    public void Delete_of_held_columns_that_splits_an_array_formula_beside_a_new_row_throws_before_the_first_change([Values("2-3", "3-3")] string columnNumbers)
    {
        using var wb = CreateWorkbook(out var ws);
        ws.Range("B6:I9").Clear();
        var table = ws.Range("B2:E5").CreateTable("T");
        var columns = table.Columns(columnNumbers);
        table.AppendData(new[] { new[] { 1, 2, 3, 4 }, new[] { 5, 6, 7, 8 } });
        ws.Range("G7:G8").FormulaArrayA1 = "A7:A8";

        Assert.Throws<InvalidOperationException>(() => columns.Delete());

        AssertTable(wb, table, "B2:E7", "v2_2", "v2_3", "v2_4", "v2_5");
        Assert.AreEqual("G7:G8", ws.Cell("G8").FormulaReference.ToString());
    }

    [Test]
    [Issue("282")]
    public void Delete_of_held_columns_removes_the_new_rows()
    {
        using var wb = CreateWorkbook(out var ws);
        ws.Range("B6:I9").Clear();
        var table = ws.Range("B2:E5").CreateTable("T");
        var columns = table.Columns("2-3");
        table.AppendData(new[] { new[] { 1, 2, 3, 4 }, new[] { 5, 6, 7, 8 } });
        ws.Range("G2:G7").FormulaArrayA1 = "A2:A7";

        columns.Delete();

        AssertTable(wb, table, "B2:C7", "v2_2", "v2_5");
        CollectionAssert.AreEqual(new XLCellValue[] { 1, 4, 5, 8 }, ws.Range("B6:C7").Cells().Select(cell => cell.Value));
        Assert.AreEqual("E2:E7", ws.Cell("E2").FormulaReference.ToString());
    }

    // The column of a range deletes only its cells, and these are not all rows of the table. It must not get the table from a column
    // of the table with the same address.
    [Test]
    [Issue("282")]
    public void Delete_of_a_column_of_a_range_does_not_use_a_table_with_the_same_cells([Values] bool tableColumnIsFirst, [Values] bool isField)
    {
        using var wb = CreateWorkbook(out var ws);
        ws.Range("B6:I9").Clear();
        var table = ws.Range("B2:D5").CreateTable("T");
        var tableColumn = tableColumnIsFirst ? table.Column(2) : null;
        var column = isField ? table.Field(1).Column : ws.Range("B2:D5").Column(2);
        tableColumn ??= table.Column(2);
        table.AppendData(new[] { new[] { "a", "b", "c" }, new[] { "d", "e", "f" } });

        Assert.Throws<InvalidOperationException>(() => column.Delete());

        Assert.AreEqual("e", ws.Cell("C7").Value);
        Assert.AreEqual("v2_3", ws.Cell("C2").Value);
        Assert.AreEqual("B2:D7", table.RangeAddress.ToString());
        Assert.Throws<InvalidOperationException>(() => tableColumn.CreateTable());
    }

    [Test]
    [Issue("282")]
    public void Column_of_a_table_moves_with_its_cells()
    {
        using var wb = CreateWorkbook(out var ws);
        var table = ws.Range("B2:D5").CreateTable("T");
        var column = table.Column(2);
        var columns = new[] { table.Column("B"), table.Columns(2, 2).Single(), table.Columns("B").Single(), table.Columns().ElementAt(1), table.ColumnsUsed().ElementAt(1) };

        ws.Column(1).InsertColumnsAfter(1);
        ws.Row(1).InsertRowsBelow(2);

        Assert.AreEqual("D4:D7", column.RangeAddress.ToString());
        Assert.That(columns, Is.All.SameAs(column));
        Assert.AreSame(column, table.Column(2));
    }

    private static void AssertTable(XLWorkbook wb, IXLTable table, string address, params string[] names)
    {
        using var stream = new MemoryStream();
        wb.SaveAs(stream);
        using var loaded = new XLWorkbook(stream);
        foreach (var checkedTable in new[] { table, loaded.Worksheet(1).Table("T") })
        {
            Assert.AreEqual(address, checkedTable.RangeAddress.ToString());
            CollectionAssert.AreEqual(names, checkedTable.Fields.Select(field => field.Name));
            CollectionAssert.AreEqual(Enumerable.Range(0, names.Length), checkedTable.Fields.Select(field => field.Index));
        }
    }

    private static XLWorkbook CreateWorkbook(out IXLWorksheet ws)
    {
        var wb = new XLWorkbook();
        ws = wb.AddWorksheet();
        foreach (var cell in ws.Range("A1:I9").Cells())
            cell.Value = $"v{cell.Address.RowNumber}_{cell.Address.ColumnNumber}";

        return wb;
    }
}
