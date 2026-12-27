using System.Collections.Generic;
using System.IO;
using System.Linq;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.Ranges;

/// <summary>
/// Tests of the visible formats after a delete of cells. The moved cells keep the formats that they had before.
/// </summary>
[TestFixture]
[Issue("277")]
public class DeletedCellFormatTests
{
    private const int LinesToCompare = 8;

    [Test]
    public void Cells_that_move_up_keep_the_format_of_their_old_row()
    {
        // Excel 16 gives this result.
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Row(6).Style.Fill.BackgroundColor = XLColor.Red;
        ws.Row(8).Style.Fill.BackgroundColor = XLColor.LightGreen;
        for (var row = 5; row <= 9; ++row)
            ws.Range(row, 1, row, 3).Value = row;

        ws.Range("A5:B5").Delete(XLShiftDeletedCells.ShiftCellsUp);

        using var ms = new MemoryStream();
        wb.SaveAs(ms, validate: true);
        using var loaded = new XLWorkbook(ms);
        foreach (var sheet in new[] { ws, loaded.Worksheet(1) })
        {
            AssertFills(sheet, "A5:A9", XLColor.Red, XLColor.NoColor, XLColor.LightGreen, XLColor.NoColor, XLColor.NoColor);
            AssertFills(sheet, "B5:B9", XLColor.Red, XLColor.NoColor, XLColor.LightGreen, XLColor.NoColor, XLColor.NoColor);
            AssertFills(sheet, "C5:C9", XLColor.NoColor, XLColor.Red, XLColor.NoColor, XLColor.LightGreen, XLColor.NoColor);
            CollectionAssert.AreEqual(new XLCellValue[] { 6, 7, 8, 9, Blank.Value }, sheet.Cells("A5:A9").Select(cell => cell.Value));
        }
    }

    [Test]
    public void Cells_that_move_left_keep_the_format_of_their_old_column()
    {
        // Excel 16 gives this result.
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Column(4).Style.Fill.BackgroundColor = XLColor.Red;

        ws.Range("C5:C6").Delete(XLShiftDeletedCells.ShiftCellsLeft);

        AssertFills(ws, "B5:F5", XLColor.NoColor, XLColor.Red, XLColor.NoColor, XLColor.NoColor, XLColor.NoColor);
        AssertFills(ws, "B6:F6", XLColor.NoColor, XLColor.Red, XLColor.NoColor, XLColor.NoColor, XLColor.NoColor);
        AssertFills(ws, "B7:F7", XLColor.NoColor, XLColor.NoColor, XLColor.Red, XLColor.NoColor, XLColor.NoColor);
    }

    [Test]
    public void Delete_makes_no_cell_when_the_format_is_the_same()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var other = wb.AddWorksheet();
        ws.Rows(3, 6).Style.Fill.BackgroundColor = XLColor.Red;
        other.Columns(8, 9).Style.Font.Bold = true;

        ws.Range("A4:B4").Delete(XLShiftDeletedCells.ShiftCellsUp);
        other.Range("G1:G1").Delete(XLShiftDeletedCells.ShiftCellsLeft);

        // The cells of row 6 come from row 7. The cells G1 and I1 come from the next column.
        CollectionAssert.AreEqual(new[] { "A6", "B6" }, ws.CellsUsed(XLCellsUsedOptions.All).Select(cell => cell.Address.ToString()));
        CollectionAssert.AreEqual(new[] { "G1", "I1" }, other.CellsUsed(XLCellsUsedOptions.All).Select(cell => cell.Address.ToString()));
    }

    /// <summary>
    /// The deleted lines start at the offset from the last line of the sheet.
    /// </summary>
    [Test]
    public void Delete_near_the_end_of_the_sheet_keeps_the_visible_formats(
        [Values] bool rows,
        [Values] bool isFullLine,
        [Values] bool hasOneEntryForLastColumns,
        [Values(1, 2)] int count,
        [Values(5, 3, 1)] int offset)
    {
        using var file = CreateFile(hasOneEntryForLastColumns);
        using var before = new XLWorkbook(file);
        using var wb = new XLWorkbook(file);
        var ws = wb.Worksheet(1);
        var old = before.Worksheet(1);
        var lastLine = rows ? XLHelper.MaxRowNumber : XLHelper.MaxColumnNumber;
        var lastCross = rows ? XLHelper.MaxColumnNumber : XLHelper.MaxRowNumber;
        var firstDeleted = lastLine - offset;
        var firstCross = isFullLine ? 1 : lastCross - 2;

        if (rows)
            ws.Range(firstDeleted, firstCross, firstDeleted + count - 1, lastCross).Delete(XLShiftDeletedCells.ShiftCellsUp);
        else
            ws.Range(firstCross, firstDeleted, lastCross, firstDeleted + count - 1).Delete(XLShiftDeletedCells.ShiftCellsLeft);

        foreach (var row in GetLastLines(XLHelper.MaxRowNumber))
        {
            foreach (var column in GetLastLines(XLHelper.MaxColumnNumber))
            {
                var (cellLine, cellCross) = rows ? (row, column) : (column, row);
                var isMoved = cellCross >= firstCross && cellLine >= firstDeleted;
                var oldLine = isMoved ? cellLine + count : cellLine;

                // The new cells at the end of the sheet have no own format.
                if (oldLine > lastLine)
                    continue;

                var oldCell = rows ? old.Cell(oldLine, column) : old.Cell(row, oldLine);
                Assert.AreEqual(GetFormat(oldCell), GetFormat(ws.Cell(row, column)), $"{row} {column}");
            }
        }

        using var saved = new MemoryStream();
        wb.SaveAs(saved, validate: true);
    }

    [Test]
    public void Delete_through_full_rows_moves_the_rows([Values(1, 2)] int count)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A5").Value = 5;
        ws.Row(3).Height = 30;
        ws.Row(5).Height = 40;
        ws.Row(5).OutlineLevel = 2;
        ws.Row(5).Style.Fill.BackgroundColor = XLColor.Red;
        ws.Row(8).Hide();

        ws.Range(3, 1, 2 + count, XLHelper.MaxColumnNumber).Delete(XLShiftDeletedCells.ShiftCellsUp);

        var newRow = ws.Row(5 - count);
        Assert.AreEqual(5, newRow.Cell(1).Value);
        Assert.AreEqual((40, 2, XLColor.Red), (newRow.Height, newRow.OutlineLevel, newRow.Style.Fill.BackgroundColor));
        Assert.AreEqual((ws.RowHeight, 0, XLColor.NoColor), (ws.Row(5).Height, ws.Row(5).OutlineLevel, ws.Row(5).Style.Fill.BackgroundColor));
        CollectionAssert.AreEqual(new[] { 8 - count }, ws.Rows().Where(row => row.IsHidden).Select(row => row.RowNumber()));
        CollectionAssert.AreEqual(new[] { newRow.Cell(1).Address.ToString() }, ws.CellsUsed(XLCellsUsedOptions.All).Select(cell => cell.Address.ToString()));
    }

    [Test]
    public void Delete_through_full_columns_moves_the_columns([Values(1, 2)] int count)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("E1").Value = 5;
        ws.Column(3).Width = 30;
        ws.Column(3).OutlineLevel = 4;
        ws.Column(5).Width = 40;
        ws.Column(5).OutlineLevel = 2;
        ws.Column(5).Style.Fill.BackgroundColor = XLColor.Red;

        ws.Range(1, 3, XLHelper.MaxRowNumber, 2 + count).Delete(XLShiftDeletedCells.ShiftCellsLeft);

        var newColumn = ws.Column(5 - count);
        Assert.AreEqual(5, newColumn.Cell(1).Value);
        Assert.AreEqual((40, 2, XLColor.Red), (newColumn.Width, newColumn.OutlineLevel, newColumn.Style.Fill.BackgroundColor));
        Assert.AreEqual((ws.ColumnWidth, 0, XLColor.NoColor), (ws.Column(5).Width, ws.Column(5).OutlineLevel, ws.Column(5).Style.Fill.BackgroundColor));
        Assert.AreEqual(2, ((XLWorksheet)ws).GetMaxColumnOutline());
    }

    [TestCase(3, 5, 3)]
    [TestCase(4, 5, 4)]
    [TestCase(5, 6, 4)]
    [TestCase(1, 2, 2)]
    [TestCase(4, 16384, null)]
    [TestCase(5, 16384, 4)]
    public void Delete_through_full_columns_keeps_the_common_properties_of_the_last_columns(int first, int last, int? expectedFirstColumn)
    {
        using var file = CreateFile(true, firstColumnOfEntry: 4);
        using var wb = new XLWorkbook(file);
        var ws = (XLWorksheet)wb.Worksheet(1);
        Assert.AreEqual(4, ws.Internals.ColumnsCollection.Tail?.FirstColumn);

        ws.Range(1, first, XLHelper.MaxRowNumber, last).Delete(XLShiftDeletedCells.ShiftCellsLeft);

        Assert.AreEqual(expectedFirstColumn, ws.Internals.ColumnsCollection.Tail?.FirstColumn);
    }

    [TestCase(16381, 16384, null)]
    [TestCase(16382, 16384, 16381)]
    public void Delete_of_full_columns_one_by_one_removes_the_common_properties_with_all_their_columns(int first, int last, int? expectedFirstColumn)
    {
        using var file = CreateFile(true);
        using var wb = new XLWorkbook(file);
        var ws = (XLWorksheet)wb.Worksheet(1);

        ws.Range(1, first, XLHelper.MaxRowNumber, last).Columns().Delete();

        Assert.AreEqual(expectedFirstColumn, ws.Internals.ColumnsCollection.Tail?.FirstColumn);
    }

    /// <summary>
    /// Create a file with formats in the last rows and columns of the sheet, and with formats of cells.
    /// </summary>
    private static MemoryStream CreateFile(bool hasOneEntryForLastColumns, int firstColumnOfEntry = XLHelper.MaxColumnNumber - 3)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Style.Font.Bold = true;
        ws.Cell("A2").Style.Font.Italic = true;
        ws.Cell("A3").Style.Fill.BackgroundColor = XLColor.Red;
        var lastColumns = hasOneEntryForLastColumns
            ? $"""<col min="{firstColumnOfEntry}" max="16384" width="30" style="1" customWidth="1"/>"""
            : """<col min="16380" max="16380" width="30" style="1" customWidth="1"/><col min="16382" max="16383" width="30" style="3" customWidth="1"/>""";
        return PackageEditor.Edit(PackageEditor.Save(wb), "xl/worksheets/sheet1.xml", _ => $"""
            <worksheet xmlns="{PackageEditor.Main}"><cols>{lastColumns}</cols><sheetData>
            <row r="1048573" s="2" customFormat="1"><c r="XFC1048573" s="3"/></row>
            <row r="1048575" s="3" customFormat="1"/>
            <row r="1048576"><c r="XFD1048576" s="2"/></row>
            </sheetData></worksheet>
            """);
    }

    private static IEnumerable<int> GetLastLines(int lastLine) => Enumerable.Range(lastLine - LinesToCompare + 1, LinesToCompare);

    private static (bool, bool, XLColor) GetFormat(IXLCell cell)
    {
        return (cell.Style.Font.Bold, cell.Style.Font.Italic, cell.Style.Fill.BackgroundColor);
    }

    private static void AssertFills(IXLWorksheet ws, string area, params XLColor[] expected)
    {
        CollectionAssert.AreEqual(expected, ws.Range(area).Cells().Select(cell => cell.Style.Fill.BackgroundColor));
    }
}
