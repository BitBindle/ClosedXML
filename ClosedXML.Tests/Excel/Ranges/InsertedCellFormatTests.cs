using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.Ranges;

[TestFixture]
[Issue("232")]
public class InsertedCellFormatTests
{
    [TestCase("range below")]
    [TestCase("range above")]
    [TestCase("cells below")]
    [TestCase("cells above")]
    public void New_cells_have_the_format_of_the_row_above(string insert)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Row(2).Style.Fill.BackgroundColor = XLColor.Red;

        switch (insert)
        {
            case "range below":
                ws.Range("B2:C2").InsertRowsBelow(1);
                break;
            case "range above":
                ws.Range("B3:C3").InsertRowsAbove(1);
                break;
            case "cells below":
                ws.Range("B2:C2").Cells().ToList().ForEach(cell => cell.InsertCellsBelow(1));
                break;
            default:
                ws.Range("B3:C3").Cells().ToList().ForEach(cell => cell.InsertCellsAbove(1));
                break;
        }

        AssertRedCells(ws, "A1:D5", "A2:D2", "B3:C3");
    }

    [TestCase("range after")]
    [TestCase("range before")]
    [TestCase("cells after")]
    [TestCase("cells before")]
    public void New_cells_have_the_format_of_the_column_on_the_left(string insert)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Column(2).Style.Fill.BackgroundColor = XLColor.Red;

        switch (insert)
        {
            case "range after":
                ws.Range("B2:B3").InsertColumnsAfter(1);
                break;
            case "range before":
                ws.Range("C2:C3").InsertColumnsBefore(1);
                break;
            case "cells after":
                ws.Range("B2:B3").Cells().ToList().ForEach(cell => cell.InsertCellsAfter(1));
                break;
            default:
                ws.Range("C2:C3").Cells().ToList().ForEach(cell => cell.InsertCellsBefore(1));
                break;
        }

        AssertRedCells(ws, "A1:E4", "B1:B4", "C2:C3");
    }

    [Test]
    public void New_cells_in_a_formatted_row_have_no_format_like_the_cells_above([Values(1, 3)] int count)
    {
        // Excel 16 gives this result: the new cells have no fill and the moved cells stay red.
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Row(6).Style.Fill.BackgroundColor = XLColor.Red;
        ws.Cell("A6").Value = "Moved";

        ws.Range("A6:B6").InsertRowsAbove(count);

        AssertRedCells(ws, "A4:D10", "C6:D6", $"A{6 + count}:B{6 + count}");
        Assert.AreEqual("Moved", ws.Cell(6 + count, 1).Value);

        using var ms = new MemoryStream();
        wb.SaveAs(ms, validate: true);
        using var loaded = new XLWorkbook(ms);
        AssertRedCells(loaded.Worksheet(1), "A4:D10", "C6:D6", $"A{6 + count}:B{6 + count}");
    }

    [Test]
    public void New_cells_in_a_formatted_column_have_no_format_like_the_cells_on_the_left([Values(1, 3)] int count)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Column(6).Style.Fill.BackgroundColor = XLColor.Red;

        ws.Range("F1:F2").InsertColumnsBefore(count);

        AssertRedCells(ws, "D1:K4", "F3:F4", $"{XLHelper.GetColumnLetterFromNumber(6 + count)}1:{XLHelper.GetColumnLetterFromNumber(6 + count)}2");
    }

    [Test]
    public void Moved_cells_keep_the_format_of_their_old_row()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Column(1).Style.Font.Bold = true;
        ws.Rows(4, 5).Style.Fill.BackgroundColor = XLColor.Red;
        ws.Row(8).Style.Fill.BackgroundColor = XLColor.Blue;
        ws.Cell("B8").Style.Fill.BackgroundColor = XLColor.Green;

        ws.Range("A3:B3").InsertRowsAbove(1);

        AssertRedCells(ws, "A1:C10", "C4:C5", "A5:B6");
        CollectionAssert.AreEqual(new[] { XLColor.Blue, XLColor.Green }, ws.Cells("A9:B9").Select(cell => cell.Style.Fill.BackgroundColor));
        CollectionAssert.AreEqual(new[] { XLColor.NoColor, XLColor.NoColor, XLColor.Blue }, ws.Cells("A8:C8").Select(cell => cell.Style.Fill.BackgroundColor));
        Assert.IsTrue(ws.Cells("A1:A10").All(cell => cell.Style.Font.Bold));
    }

    [Test]
    public void Moved_cells_keep_the_format_of_their_old_column()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Columns(4, 5).Style.Fill.BackgroundColor = XLColor.Red;
        ws.Column(7).Style.Fill.BackgroundColor = XLColor.Blue;
        ws.Cell("G2").Style.Fill.BackgroundColor = XLColor.Green;

        ws.Range("B1:B2").InsertColumnsBefore(1);

        AssertRedCells(ws, "A1:J3", "D3:E3", "E1:F2");
        CollectionAssert.AreEqual(new[] { XLColor.Blue, XLColor.Green, XLColor.NoColor }, ws.Cells("H1:H3").Select(cell => cell.Style.Fill.BackgroundColor));
        CollectionAssert.AreEqual(new[] { XLColor.NoColor, XLColor.NoColor, XLColor.Blue }, ws.Cells("G1:G3").Select(cell => cell.Style.Fill.BackgroundColor));
    }

    [Test]
    public void Moved_cells_keep_their_format_before_the_common_format_of_the_last_columns()
    {
        using var file = CreateFileWithRedLastColumns();
        using var wb = new XLWorkbook(file);
        var sheet = wb.Worksheet(1);

        sheet.Range("B1:B1").InsertColumnsBefore(2);

        AssertRedCells(sheet, "A1:H2", "D2:H2", "F1:H1");
        Assert.AreEqual(XLColor.Red, sheet.Cell("XFD1").Style.Fill.BackgroundColor);
    }

    [Test]
    public void New_cells_have_the_own_formats_of_the_cells_above()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Row(2).Style.Font.Bold = true;
        ws.Cell("B2").Style.Fill.BackgroundColor = XLColor.Red;

        ws.Range("A3:C3").InsertRowsAbove(2);

        AssertRedCells(ws, "A1:D6", "B2:B4");
        CollectionAssert.AreEqual(new[] { "A3", "A4", "B3", "B4", "C3", "C4" }, ws.Cells("A3:D5").Where(cell => cell.Style.Font.Bold).Select(cell => cell.Address.ToString()).OrderBy(address => address).ToList());
    }

    [Test]
    public void Insert_makes_no_cell_when_the_format_is_the_same()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Rows(2, 5).Style.Fill.BackgroundColor = XLColor.Red;

        ws.Range("A3:B4").InsertRowsAbove(1);

        // The cells of row 6 come from the red row 5. The row has no format.
        CollectionAssert.AreEqual(new[] { "A6", "B6" }, ws.CellsUsed(XLCellsUsedOptions.All).Select(cell => cell.Address.ToString()).ToList());
        AssertRedCells(ws, "A1:C7", "A2:C5", "A6:B6");
    }

    [Test]
    public void Insert_above_the_first_row_keeps_the_formats_of_the_moved_cells()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Row(1).Style.Fill.BackgroundColor = XLColor.Red;

        ws.Range("A1:B1").InsertRowsAbove(1);

        AssertRedCells(ws, "A2:C3", "A2:B2");
    }

    [Test]
    public void New_cells_in_the_first_row_or_column_have_the_default_format([Values] bool isLoaded)
    {
        // Excel 16 gives this result: the new cells C1:D1 and A5:A6 have the default format.
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Row(1).Style.Fill.BackgroundColor = XLColor.Red;
        ws.Column(1).Style.Fill.BackgroundColor = XLColor.Red;

        ws.Range("C1:D1").InsertRowsAbove(1);
        ws.Range("A5:A6").InsertColumnsBefore(1);

        using var ms = new MemoryStream();
        wb.SaveAs(ms, validate: true);
        using var loaded = new XLWorkbook(ms);
        AssertRedCells(isLoaded ? loaded.Worksheet(1) : ws, "A1:F7", "A1:B1", "E1:F1", "C2:D2", "A2:A4", "B5:B6", "A7");
    }

    [Test]
    public void New_header_row_in_the_first_row_has_the_default_format()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertTable(new[] { new { First = 1, Second = 2 } });
        var table = ws.Table(0);
        table.ShowHeaderRow = false;
        ws.Row(1).Delete();
        ws.Row(1).Style.Fill.BackgroundColor = XLColor.Red;

        table.ShowHeaderRow = true;

        Assert.AreEqual("A1:B2", table.RangeAddress.ToString());
        AssertRedCells(ws, "A1:D3", "C1:D1", "A2:B2");
    }

    [Test]
    public void New_cells_in_the_first_row_have_the_default_format_in_a_sheet_with_a_format()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Style.Font.Bold = true;
        ws.Column(2).Style.Fill.BackgroundColor = XLColor.Red;

        ws.Range("A1:B1").InsertRowsAbove(2);

        AssertRedCells(ws, "A1:C4", "B3:B4");
        Assert.IsFalse(ws.Cells("A1:B2").Any(cell => cell.Style.Font.Bold));
        Assert.IsTrue(ws.Cells("A3:B4").All(cell => cell.Style.Font.Bold));
    }

    [Test]
    public void New_cells_in_the_first_row_or_column_do_not_have_the_format_of_the_last_columns()
    {
        // The two entries have all columns of the sheet. The load then also uses the last entry as the format of the sheet.
        using var file = CreateFileWithRedLastColumns("""<col min="1" max="3" width="20" customWidth="1"/>""");
        using var wb = new XLWorkbook(file);
        var sheet = wb.Worksheet(1);

        sheet.Range("A1:B1").InsertRowsAbove(1);
        sheet.Range("A4:A5").InsertColumnsBefore(1);

        AssertRedCells(sheet, "A1:E6", "D1:E3", "E4:E5", "D6:E6");
        CollectionAssert.IsEmpty(sheet.Range("A1:C6").CellsUsed(XLCellsUsedOptions.All));
    }

    [Test]
    public void Insert_moves_formats_out_of_the_sheet()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Row(XLHelper.MaxRowNumber).Style.Fill.BackgroundColor = XLColor.Red;
        ws.Column(XLHelper.MaxColumnNumber).Style.Font.Bold = true;

        ws.Range("A5:A5").InsertRowsAbove(1);
        ws.Range("A7:A7").InsertColumnsBefore(1);

        Assert.AreEqual(XLColor.NoColor, ws.Cell("A1048576").Style.Fill.BackgroundColor);
        Assert.AreEqual(XLColor.Red, ws.Cell("B1048576").Style.Fill.BackgroundColor);
        Assert.IsFalse(ws.Cell("XFD7").Style.Font.Bold);
        Assert.IsTrue(ws.Cell("XFD6").Style.Font.Bold);
    }

    [Test]
    public void Insert_through_full_rows_moves_the_rows([Values] bool formatFromAbove, [Values("A3:XFD3", "A3:XFD5")] string range)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A3").Value = 5;
        ws.Row(3).Height = 40;
        ws.Row(3).OutlineLevel = 2;
        ws.Row(3).Style.Fill.BackgroundColor = XLColor.Red;
        ws.Row(2).Style.Font.Bold = true;

        var rows = ((XLRange)ws.Range(range)).InsertRowsAbove(false, 2, formatFromAbove);

        Assert.AreEqual(5, ws.Cell("A5").Value);
        AssertRedCells(ws, "A1:C7", "A5:C5");
        Assert.AreEqual((40, 2), (ws.Row(5).Height, ws.Row(5).OutlineLevel));
        foreach (var row in ws.Rows(3, 4))
            Assert.AreEqual((0, formatFromAbove, formatFromAbove), (row.OutlineLevel, row.Style.Font.Bold, row.Cell(2).Style.Font.Bold));

        // Row 3 keeps its height, because only its old cells move.
        Assert.AreEqual((40, ws.RowHeight), (ws.Row(3).Height, ws.Row(4).Height));
        CollectionAssert.AreEqual(new[] { "3:3", "4:4" }, rows.Select(row => row.RangeAddress.ToString()).ToList());
        CollectionAssert.AreEqual(new[] { "A5" }, ws.CellsUsed(XLCellsUsedOptions.All).Select(cell => cell.Address.ToString()).ToList());
    }

    [Test]
    public void Insert_through_full_columns_moves_the_columns([Values] bool formatFromLeft, [Values("C1:C1048576", "C1:E1048576")] string range)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("C1").Value = 5;
        ws.Column(3).Width = 40;
        ws.Column(3).OutlineLevel = 2;
        ws.Column(3).Style.Fill.BackgroundColor = XLColor.Red;
        ws.Column(2).Style.Font.Bold = true;

        var columns = ((XLRange)ws.Range(range)).InsertColumnsBefore(false, 2, formatFromLeft);

        Assert.AreEqual(5, ws.Cell("E1").Value);
        AssertRedCells(ws, "A1:G3", "E1:E3");
        Assert.AreEqual((40, 2), (ws.Column(5).Width, ws.Column(5).OutlineLevel));
        foreach (var column in ws.Columns(3, 4))
            Assert.AreEqual((0, formatFromLeft, formatFromLeft), (column.OutlineLevel, column.Style.Font.Bold, column.Cell(2).Style.Font.Bold));

        // Column 3 keeps its width, because only its old cells move.
        Assert.AreEqual((40, ws.ColumnWidth), (ws.Column(3).Width, ws.Column(4).Width));
        CollectionAssert.AreEqual(new[] { "C:C", "D:D" }, columns.Select(column => column.RangeAddress.ToString()).ToList());
    }

    [Test]
    public void New_full_rows_and_columns_have_the_formats_of_the_cells_beside_them()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Column(2).Style.Font.Bold = true;
        ws.Row(2).Style.Font.Italic = true;
        ws.Cell("C2").Style.Fill.BackgroundColor = XLColor.Red;
        ws.Cell("B4").Style.Fill.BackgroundColor = XLColor.Red;
        var row = GetFormats(ws.Cells("A2:D2"));
        var column = GetFormats(ws.Cells("B1:B5"));

        ws.Range("3:3").InsertRowsAbove(1);
        CollectionAssert.AreEqual(row, GetFormats(ws.Cells("A3:D3")));

        ws.Row(3).Delete();
        ws.Range("C:C").InsertColumnsBefore(1);
        CollectionAssert.AreEqual(column, GetFormats(ws.Cells("C1:C5")));

        static List<(bool, bool, XLColor)> GetFormats(IXLCells cells)
        {
            return cells.Select(cell => (cell.Style.Font.Bold, cell.Style.Font.Italic, cell.Style.Fill.BackgroundColor)).ToList();
        }
    }

    [Test]
    public void Insert_through_full_columns_keeps_the_common_properties_of_the_last_columns()
    {
        using var file = CreateFileWithRedLastColumns();
        using var wb = new XLWorkbook(file);
        var sheet = wb.Worksheet(1);

        sheet.Range("D:D").InsertColumnsBefore(1);

        AssertRedCells(sheet, "A1:G2", "E1:G2");
        var width = sheet.Column(9).Width;
        Assert.AreNotEqual(sheet.ColumnWidth, width);
        Assert.AreEqual((width, width), (sheet.Column(4).Width, sheet.Column(5).Width));
    }

    [Test]
    public void Insert_of_full_rows_or_columns_that_do_not_fit_does_not_change_the_sheet([Values] bool isRow)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var lastAddress = isRow ? "A1048576" : "XFD1";
        ws.Cell(lastAddress).Value = 5;
        ws.Row(XLHelper.MaxRowNumber).Height = 40;
        ws.Column(XLHelper.MaxColumnNumber).Width = 40;

        if (isRow)
            Assert.Catch<ArgumentException>(() => ws.Range("1048575:1048575").InsertRowsAbove(3));
        else
            Assert.Catch<ArgumentException>(() => ws.Range("XFC:XFC").InsertColumnsBefore(3));

        Assert.AreEqual(5, ws.Cell(lastAddress).Value);
        Assert.AreEqual((40, 40), (ws.Row(XLHelper.MaxRowNumber).Height, ws.Column(XLHelper.MaxColumnNumber).Width));
    }

    /// <summary>
    /// Create a file that has one entry for the columns from D to the last column of the sheet.
    /// </summary>
    private static MemoryStream CreateFileWithRedLastColumns(string otherColumns = "")
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A9").Style.Fill.BackgroundColor = XLColor.Red;
        return PackageEditor.Edit(PackageEditor.Save(wb), "xl/worksheets/sheet1.xml", _ => $"""
            <worksheet xmlns="{PackageEditor.Main}"><cols>{otherColumns}<col min="4" max="16384" width="30" style="1" customWidth="1"/></cols><sheetData/></worksheet>
            """);
    }

    private static void AssertRedCells(IXLWorksheet ws, string area, params string[] redAreas)
    {
        var expected = redAreas.SelectMany(redArea => ws.Range(redArea).Cells()).Select(cell => cell.Address.ToString()).OrderBy(address => address, StringComparer.Ordinal).ToList();
        var actual = ws.Range(area).Cells().Where(cell => cell.Style.Fill.BackgroundColor.Equals(XLColor.Red)).Select(cell => cell.Address.ToString()).OrderBy(address => address, StringComparer.Ordinal).ToList();
        CollectionAssert.AreEqual(expected, actual);
    }
}
