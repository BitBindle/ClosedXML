#nullable enable

using System;
using System.Linq;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.Tables;

/// <summary>
/// A delete can't remove the header row of a table without the rest of the table. In Excel 16 for Windows, the command
/// "Delete" is not available for the sheet row of a header row.
/// </summary>
[TestFixture]
[Issue("251")]
public class TableHeaderRowDeleteTests
{
    private static readonly TestCaseData[] DeletesOfHeaderRow = new (string Name, Action<IXLWorksheet> Delete)[]
    {
        ("row of the sheet", ws => ws.Row(3).Delete()),
        ("rows of the sheet", ws => ws.Rows(1, 4).Delete()),
        ("rows one by one", ws => ws.Rows("3,5").Delete()),
        ("header row of the table", ws => ws.Table("T").HeadersRow()!.Delete()),
        ("cells of the table", ws => ws.Range("B3:C5").Delete(XLShiftDeletedCells.ShiftCellsUp)),
        ("more cells of the row", ws => ws.Range("A2:D3").Delete(XLShiftDeletedCells.ShiftCellsUp)),
        ("rows of a range one by one", ws => ws.Range("B3:C4").Rows().Delete())
    }.Select(x => new TestCaseData(x.Delete).SetArgDisplayNames(x.Name)).ToArray();

    [TestCaseSource(nameof(DeletesOfHeaderRow))]
    public void Delete_of_the_header_row_throws_and_does_not_change_the_sheet(Action<IXLWorksheet> delete)
    {
        using var wb = CreateTable();
        var ws = wb.Worksheet(1);

        var ex = Assert.Throws<InvalidOperationException>(() => delete(ws))!;

        StringAssert.Contains("would delete the header row of the table 'T'", ex.Message);
        Assert.AreEqual("B3:C6", ws.Table("T").RangeAddress.ToString());
        CollectionAssert.AreEqual(new XLCellValue[] { "One", "Two", 1, 2, 3, 4, 5, 6, "below" }, ws.CellsUsed().Select(cell => cell.Value));
    }

    private static readonly TestCaseData[] DeletesOfTable = new (string Name, Action<IXLWorksheet> Delete)[]
    {
        ("rows of the sheet", ws => ws.Rows(3, 6).Delete()),
        ("rows one by one", ws => ws.Rows("3,4,5,6").Delete()),
        ("cells of the table", ws => ws.Range("B3:C6").Delete(XLShiftDeletedCells.ShiftCellsUp)),
        ("shift to the left", ws => ws.Range("B3:C6").Delete(XLShiftDeletedCells.ShiftCellsLeft)),
        ("columns of the sheet", ws => ws.Columns("B:C").Delete())
    }.Select(x => new TestCaseData(x.Delete).SetArgDisplayNames(x.Name)).ToArray();

    [TestCaseSource(nameof(DeletesOfTable))]
    public void Delete_of_the_full_table_removes_the_table(Action<IXLWorksheet> delete)
    {
        using var wb = CreateTable();
        var ws = wb.Worksheet(1);

        delete(ws);

        Assert.IsEmpty(ws.Tables);
    }

    [Test]
    public void Delete_moves_or_shortens_a_table_that_keeps_its_header_row()
    {
        using var wb = CreateTable();
        var ws = wb.Worksheet(1);

        ws.Rows("1,4").Delete();

        Assert.AreEqual("B2:C4", ws.Table("T").RangeAddress.ToString());
        Assert.AreEqual("One", ws.Cell("B2").Value);
        Assert.AreEqual(3, ws.Cell("B3").Value);
    }

    [Test]
    public void Delete_of_the_first_row_of_a_table_without_a_header_row_keeps_the_names()
    {
        using var wb = CreateTable();
        var ws = wb.Worksheet(1);
        var table = ws.Table("T");
        table.ShowHeaderRow = false;

        ws.Row(4).Delete();

        Assert.AreEqual("B4:C5", table.RangeAddress.ToString());
        CollectionAssert.AreEqual(new[] { "One", "Two" }, table.Fields.Select(field => field.Name));
    }

    [Test]
    [Issue("251")]
    public void Transpose_can_not_delete_the_header_row_without_the_table()
    {
        using var wb = CreateTable();
        var ws = wb.Worksheet(1);
        ws.Cell("A1").Value = "first";

        // The new range has two rows, so the transpose deletes the rows below it.
        var exception = Assert.Throws<InvalidOperationException>(() => ws.Range("B1:C4").Transpose(XLTransposeOptions.MoveCells));

        StringAssert.Contains("header row of the table 'T'", exception!.Message);
        Assert.AreEqual(("first", "B3:C6"), (ws.Cell("A1").GetText(), ws.Table("T").RangeAddress.ToString()));
    }

    /// <summary>
    /// Creates the table T in B3:C6 with the columns One and Two, and a text in B8.
    /// </summary>
    private static XLWorkbook CreateTable()
    {
        var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("B3").InsertData(new[] { new object[] { "One", "Two" }, [1, 2], [3, 4], [5, 6] });
        ws.Cell("B8").Value = "below";
        ws.Range("B3:C6").CreateTable("T");
        return wb;
    }
}
