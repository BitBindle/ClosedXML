using ClosedXML.Excel;
using NUnit.Framework;
using System.Linq;

namespace ClosedXML.Tests.Excel.Tables;

/// <summary>
/// The rows of a table after a change of its range. The expected ranges and cells come from the dialog "Resize Table" of Excel 16
/// for Windows.
/// </summary>
[TestFixture]
public class TableResizeRowsTests
{
    [TestCase("A5:C8", "A5:C9", 9, "one,two,three", "four")]
    [TestCase("A5:C12", "A5:C12", 12, "one,two,three,four,,", "")]
    [TestCase("A5:D10", "A5:D10", 10, "one,two,three,four", "")]
    [Issue("428")]
    public void Totals_row_is_where_Excel_puts_it(string newRange, string expectedRange, int totalsRow, string firstColumn, string rowBelowTable)
    {
        using var wb = CreateTable(out var table);
        var ws = table.Worksheet;

        table.Resize(newRange);

        Assert.AreEqual((expectedRange, totalsRow), (table.RangeAddress.ToString(), table.TotalsRow()!.RowNumber()));
        Assert.AreEqual(firstColumn, string.Join(",", table.Field("Name").DataCells.Select(cell => cell.GetString())));
        Assert.AreEqual(rowBelowTable, ws.Cell(totalsRow + 1, 1).GetString());
        Assert.AreEqual("SUBTOTAL(109,[Double])", ws.Cell(totalsRow, 3).FormulaA1);
    }

    [Test]
    [Issue("428")]
    public void New_rows_have_only_the_formula_of_the_column()
    {
        using var wb = CreateTable(out var table);
        var ws = table.Worksheet;

        table.Resize("A5:C12");

        Assert.AreEqual(("B10*2", "B11*2"), (ws.Cell("C10").FormulaA1, ws.Cell("C11").FormulaA1));
        Assert.IsTrue(ws.Range("A10:B11").IsEmpty(XLCellsUsedOptions.Contents));
        Assert.AreEqual("Total", ws.Cell("A12").Value);
    }

    [Test]
    public void New_rows_keep_the_data_of_the_user([Values] bool hasTotalsRow)
    {
        using var wb = CreateTable(out var table);
        var ws = table.Worksheet;
        table.ShowTotalsRow = hasTotalsRow;
        var firstNewRow = hasTotalsRow ? 11 : 10;
        ws.Cell(firstNewRow, 3).Value = 7;

        table.Resize("A5:C13");

        var newCells = table.Field("Double").DataCells.Skip(4).ToList();
        var userCell = newCells.Single(cell => !cell.HasFormula);
        Assert.AreEqual(7, userCell.Value);
        CollectionAssert.AreEqual(
            newCells.Where(cell => cell != userCell).Select(cell => $"B{cell.Address.RowNumber}*2"),
            newCells.Where(cell => cell != userCell).Select(cell => cell.FormulaA1));
    }

    [Test]
    public void New_header_row_does_not_give_the_formula_to_the_rows()
    {
        using var wb = CreateTable(out var table);
        table.ShowTotalsRow = false;

        table.Resize("A6:C12");

        Assert.IsTrue(table.Worksheet.Range("A10:C12").IsEmpty(XLCellsUsedOptions.Contents));
    }

    [Test]
    public void Column_that_the_resize_removes_has_no_formula_in_the_new_rows()
    {
        using var wb = CreateTable(out var table);

        table.Resize("A5:B12");

        Assert.IsTrue(table.Worksheet.Range("C10:C12").IsEmpty(XLCellsUsedOptions.Contents));
    }

    private static XLWorkbook CreateTable(out IXLTable table)
    {
        var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A5").InsertData(new object[] { ("Name", "Number", "Double"), ("one", 1, 0), ("two", 2, 0), ("three", 3, 0), ("four", 4, 0) });
        for (var row = 6; row <= 9; ++row)
            ws.Cell(row, 3).FormulaA1 = $"B{row}*2";

        table = ws.Range("A5:C9").CreateTable("T");
        table.ShowTotalsRow = true;
        table.Field("Name").TotalsRowLabel = "Total";
        table.Field("Double").TotalsRowFunction = XLTotalsRowFunction.Sum;
        return wb;
    }
}
