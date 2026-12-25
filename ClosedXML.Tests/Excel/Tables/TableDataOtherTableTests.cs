using System;
using System.Collections.Generic;
using System.Linq;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.Tables;

/// <summary>
/// Tests of new data rows that write header cells of a different table. The table is in B1:C3, and the first new row is row 4. Each
/// other cell has its row and its column as text.
/// </summary>
[TestFixture]
internal class TableDataOtherTableTests
{
    [TestCase("A4:B6", "A4", "x,1")]
    [TestCase("C4:E6", "D4", "1,x")]
    [TestCase("A4:D6", "A4", "1,x")]
    [TestCase("A4:D6", "D4", "x,1")]
    [TestCase("C4:F6", "A1", "1,2,x,x")]
    [TestCase("A5:B7", "A5", "x,1")]
    [Issue("283")]
    public void Data_that_gives_equal_names_does_not_change_the_table(string otherRange, string headerCell, string record)
    {
        foreach (var append in new[] { true, false })
        {
            using var wb = CreateTable(out var ws, out var table);
            ws.Cell(headerCell).Value = "x";
            var other = ws.Range(otherRange).CreateTable("U");
            var rowsBefore = other.RangeAddress.FirstAddress.RowNumber - 4 + (append ? 0 : 2);
            var data = Enumerable.Repeat(new[] { "1", "2" }, rowsBefore).Append(record.Split(',')).ToList();

            AssertThrowsWithoutChange(ws, () => _ = append ? table.AppendData(data) : table.ReplaceData(data));
        }
    }

    // The new rows get the values of the last data row in the columns without data.
    [TestCase("C4:E6", "D4", "1")]
    [TestCase("B4:D6", "A1", "x")]
    [Issue("283")]
    public void Copy_of_an_extra_column_that_gives_equal_names_does_not_change_the_table(string otherRange, string headerCell, string value)
    {
        foreach (var append in new[] { true, false })
        {
            using var wb = CreateTable(out var ws, out var table);
            ws.Cell(headerCell).Value = "x";
            ws.Cell("C3").Value = "x";
            ws.Range(otherRange).CreateTable("U");
            var data = Enumerable.Repeat(new[] { value }, append ? 1 : 3).ToList();

            AssertThrowsWithoutChange(ws, () => _ = append ? table.AppendData(data) : table.ReplaceData(data, propagateExtraColumns: true));
        }
    }

    // The insert of the row makes B4 blank. The header texts are then different, and the write of the data makes them equal again.
    [Test]
    [Issue("283")]
    public void Data_that_gives_equal_names_to_a_table_with_equal_header_texts_does_not_change_the_table()
    {
        using var wb = CreateTable(out var ws, out var table);
        ws.Cell("A4").Value = "x";
        ws.Cell("B4").Value = "x";
        ws.Range("A4:B6").CreateTable("U");

        AssertThrowsWithoutChange(ws, () => table.AppendData(new[] { new[] { "x", "y" } }));
    }

    [TestCase("x", "y")]
    [TestCase("x", "=\"x\"")]
    [TestCase("4_3", "x")]
    [Issue("283")]
    public void Data_with_different_names_can_write_the_header_row_of_a_table_partly_below(string value, string extraValue)
    {
        using var wb = CreateTable(out var ws, out var table);
        ws.Range("C4:E6").CreateTable("U");
        if (extraValue.StartsWith('='))
            ws.Cell("C3").FormulaA1 = extraValue;
        else
            ws.Cell("C3").Value = extraValue;

        table.AppendData(new[] { new[] { value } });

        Assert.AreEqual("B1:C4", table.RangeAddress.ToString());
        Assert.AreEqual(value, ws.Cell("B4").Value);
        Assert.AreEqual(extraValue.Trim('=', '"'), ws.Cell("C4").Value);
    }

    // The write of a text removes one quote from its start. The text of a header cell keeps its quote.
    [Test]
    [Issue("283")]
    public void Quote_at_the_start_of_a_header_text_is_a_part_of_the_name()
    {
        using var wb = CreateTable(out var ws, out var table);
        ws.Cell("A4").Value = "''x";
        ws.Range("A4:B6").CreateTable("U");
        Assert.AreEqual("'x", ws.Cell("A4").Value);

        AssertThrowsWithoutChange(ws, () => table.AppendData(new[] { new[] { "''x", "y" } }), "'x");
        table.AppendData(new[] { new[] { "x", "y" } });

        Assert.AreEqual("x", ws.Cell("B4").Value);
        Assert.AreEqual("B1:C4", table.RangeAddress.ToString());
    }

    // The header row of the different table is in the new rows. The last new row is after the last row of the sheet.
    [TestCase("E1048574:F1048576")]
    [TestCase("A1048574:B1048576")]
    [Issue("283")]
    public void Data_with_too_many_rows_beside_a_different_table_throws_the_documented_exception(string otherRange)
    {
        foreach (var append in new[] { true, false })
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            foreach (var cell in ws.Range("A1048570:F1048574").Cells(cell => cell.Address.ColumnNumber is 2 or 3 || cell.Address.RowNumber == 1048574))
                cell.Value = cell.Address.ToString();
            var table = ws.Range("B1048570:C1048572").CreateTable("T");
            ws.Range(otherRange).CreateTable("U");
            var data = Enumerable.Repeat(new[] { "x", "y" }, append ? 5 : 7).ToList();

            var exception = Assert.Throws<InvalidOperationException>(() => _ = append ? table.AppendData(data) : table.ReplaceData(data));

            Assert.AreEqual("The sheet has no space for 5 new rows of the table 'T'.", exception.Message);
            Assert.AreEqual("B1048570:C1048572", table.RangeAddress.ToString());
        }
    }

    [Test]
    [Issue("283")]
    public void Record_without_a_value_does_not_copy_the_first_column()
    {
        using var wb = CreateTable(out var ws, out var table);
        ws.Cell("A4").Value = "x";
        ws.Cell("B3").Value = "x";
        ws.Range("A4:B6").CreateTable("U");

        table.AppendData(new[] { new object[0] });

        Assert.AreEqual("B1:C4", table.RangeAddress.ToString());
        Assert.AreNotEqual("x", ws.Cell("B4").Value);
        Assert.AreEqual("3_3", ws.Cell("C4").Value);
    }

    // The insert moves all cells of this table, so its header row can have the same text as the data.
    [Test]
    [Issue("283")]
    public void Data_does_not_write_the_header_row_of_a_table_below()
    {
        using var wb = CreateTable(out var ws, out var table);
        var other = ws.Range("B4:C6").CreateTable("U");

        table.AppendData(new[] { new[] { "x", "x" } });

        Assert.AreEqual("B5:C7", other.RangeAddress.ToString());
        CollectionAssert.AreEqual(new[] { "4_2", "4_3" }, other.Fields.Select(field => field.Name));
    }

    private static void AssertThrowsWithoutChange(IXLWorksheet ws, Action action, string name = "x")
    {
        var oldState = GetState(ws);

        var exception = Assert.Catch<ArgumentException>(() => action());

        StringAssert.Contains($"more than one field name '{name}'", exception.Message);
        CollectionAssert.AreEqual(oldState, GetState(ws));
    }

    private static List<string> GetState(IXLWorksheet ws)
    {
        var addresses = ws.Tables.Select(table => table.RangeAddress.ToString());
        return ws.Range("A1:H12").Cells().Select(cell => cell.GetString()).Concat(addresses).ToList();
    }

    private static XLWorkbook CreateTable(out IXLWorksheet ws, out IXLTable table)
    {
        var wb = new XLWorkbook();
        ws = wb.AddWorksheet();
        foreach (var cell in ws.Range("A1:H9").Cells())
            cell.Value = $"{cell.Address.RowNumber}_{cell.Address.ColumnNumber}";

        table = ws.Range("B1:C3").CreateTable("T");
        return wb;
    }
}
