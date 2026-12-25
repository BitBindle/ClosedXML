using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.Ranges;

/// <summary>
/// Tests of the visible formats after an insert that moves cells or lines out of the sheet, or that changes a table.
/// </summary>
[TestFixture]
[Issue("232")]
public class InsertedCellFormatsAtEndTests
{
    private const int LinesToCompare = 7;

    /// <summary>
    /// The new lines start at the offset from the last line of the sheet.
    /// </summary>
    [Test]
    public void Insert_at_the_end_of_the_sheet_keeps_the_visible_formats(
        [Values] bool rows,
        [Values] bool isFullLine,
        [Values] bool isBelow,
        [Values] bool hasOneEntryForLastColumns,
        [Values(1, 2)] int count,
        [Values(3, 1)] int offset)
    {
        using var file = CreateFile(hasOneEntryForLastColumns);
        using var before = LoadWithSheetFormat(file);
        using var wb = LoadWithSheetFormat(file);
        var ws = wb.Worksheet(1);
        Assert.AreEqual(hasOneEntryForLastColumns ? 16381 : 16384, ((XLWorksheet)ws).Internals.ColumnsCollection.Tail?.FirstColumn);
        var lastLine = rows ? XLHelper.MaxRowNumber : XLHelper.MaxColumnNumber;
        var lastCross = rows ? XLHelper.MaxColumnNumber : XLHelper.MaxRowNumber;
        var firstNew = lastLine - offset;
        var firstCross = isFullLine ? 1 : lastCross - 2;
        var line = isBelow ? firstNew - 1 : firstNew;
        var range = rows ? ws.Range(line, firstCross, line, lastCross) : ws.Range(firstCross, line, lastCross, line);

        if (rows && isBelow)
            range.InsertRowsBelow(count);
        else if (rows)
            range.InsertRowsAbove(count);
        else if (isBelow)
            range.InsertColumnsAfter(count);
        else
            range.InsertColumnsBefore(count);

        var old = before.Worksheet(1);
        foreach (var row in GetLastLines(XLHelper.MaxRowNumber))
        {
            foreach (var column in GetLastLines(XLHelper.MaxColumnNumber))
            {
                var (cellLine, cellCross) = rows ? (row, column) : (column, row);
                var oldLine = cellCross < firstCross || cellLine < firstNew ? cellLine : Math.Max(cellLine - count, firstNew - 1);
                var isNew = cellCross >= firstCross && cellLine >= firstNew && cellLine < firstNew + count;
                var oldCell = rows ? old.Cell(oldLine, column) : old.Cell(row, oldLine);
                var newCell = ws.Cell(row, column);
                Assert.AreEqual(GetFormat(oldCell), GetFormat(newCell), newCell.Address.ToString());
                Assert.AreEqual(isNew ? Blank.Value : oldCell.Value, newCell.Value, newCell.Address.ToString());
            }
        }

        using var saved = new MemoryStream();
        wb.SaveAs(saved, validate: true);
        using var loaded = new XLWorkbook(saved);
        foreach (var row in GetLastLines(XLHelper.MaxRowNumber))
        {
            foreach (var column in GetLastLines(XLHelper.MaxColumnNumber))
                Assert.AreEqual(GetFormat(ws.Cell(row, column)), GetFormat(loaded.Worksheet(1).Cell(row, column)));
        }
    }

    [Test]
    public void Insert_of_full_lines_moves_the_last_lines_out_of_the_sheet([Values] bool rows)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        if (rows)
        {
            ws.Row(1048575).Height = 40;
            ws.Row(1048575).OutlineLevel = 2;
            ws.Row(1048576).Hide();
            ws.Range("1048574:1048574").InsertRowsAbove(1);
            Assert.AreEqual((40, 2, false), (ws.Row(1048576).Height, ws.Row(1048576).OutlineLevel, ws.Row(1048576).IsHidden));
            Assert.AreEqual((ws.RowHeight, 0, false), (ws.Row(1048575).Height, ws.Row(1048575).OutlineLevel, ws.Row(1048575).IsHidden));
        }
        else
        {
            ws.Column("XFC").Width = 40;
            ws.Column("XFC").OutlineLevel = 2;
            ws.Column("XFD").Hide();
            ws.Range("XFB:XFB").InsertColumnsBefore(1);
            Assert.AreEqual((40, 2, false), (ws.Column("XFD").Width, ws.Column("XFD").OutlineLevel, ws.Column("XFD").IsHidden));
        }
    }

    [Test]
    public void New_line_at_the_address_of_a_hidden_line_is_visible([Values] bool rows, [Values] bool hasOneEntryForLastColumns)
    {
        // Excel writes the width 0 for a hidden column.
        using var file = CreateFile(hasOneEntryForLastColumns, isHidden: true);
        using var wb = new XLWorkbook(file);
        var ws = wb.Worksheet(1);
        ws.Row(5).Height = 40;
        ws.Row(5).Hide();

        if (rows)
        {
            ws.Range("5:5").InsertRowsAbove(1);
            Assert.AreEqual((ws.RowHeight, false), (ws.Row(5).Height, ws.Row(5).IsHidden));
            Assert.AreEqual((40, true), (ws.Row(6).Height, ws.Row(6).IsHidden));
        }
        else
        {
            ws.Range("XFA:XFA").InsertColumnsBefore(1);
            Assert.AreEqual((ws.ColumnWidth, false), (ws.Column("XFA").Width, ws.Column("XFA").IsHidden));
            Assert.IsTrue(ws.Column("XFB").IsHidden);
            Assert.Less(ws.Column("XFB").Width, 1);
        }
    }

    [Test]
    public void New_column_between_hidden_columns_with_a_common_entry_is_visible([Values] bool isOldColumnVisible)
    {
        using var file = CreateFile(hasOneEntryForLastColumns: true, isHidden: true);
        using var wb = new XLWorkbook(PackageEditor.Edit(file, "xl/worksheets/sheet1.xml", xml => xml.Replace("hidden=\"1\"", "hidden=\"1\" outlineLevel=\"2\"")));
        var ws = wb.Worksheet(1);
        if (isOldColumnVisible)
        {
            ws.Column("XFB").Unhide();
            ws.Column("XFB").Width = 30;
        }

        ws.Range("XFB:XFB").InsertColumnsBefore(1);

        using var saved = new XLWorkbook(PackageEditor.Save(wb));
        foreach (var sheet in new[] { ws, saved.Worksheet(1) })
        {
            Assert.AreEqual((isOldColumnVisible ? 30 : ws.ColumnWidth, 0, false), GetState("XFB"));
            Assert.AreEqual((isOldColumnVisible ? 30 : 0, 2, !isOldColumnVisible), GetState("XFC"));
            Assert.IsTrue(sheet.Column("XFA").IsHidden);
            Assert.IsTrue(sheet.Column("XFD").IsHidden);

            // The load subtracts the padding of a cell from the width, so the width 0 of the file is negative.
            (double, int, bool) GetState(string column)
            {
                return (Math.Round(Math.Max(0, sheet.Column(column).Width), 2), sheet.Column(column).OutlineLevel, sheet.Column(column).IsHidden);
            }
        }
    }

    [TestCase("append", "A5:B6", 7)]
    [TestCase("replace", "A5:B6", 7)]
    [TestCase("insert below", "A5:B5", 6)]
    [TestCase("totals", "A5:B5", 6)]
    public void New_rows_at_the_end_of_a_table_have_the_format_of_its_last_row(string change, string newCells, int belowRow)
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb, 1);
        var ws = table.Worksheet;

        switch (change)
        {
            case "append":
                table.AppendData(new object[] { (7, 8), (9, 10) });
                break;
            case "replace":
                table.ReplaceData(new object[] { (1, 2), (3, 4), (5, 6), (7, 8), (9, 10) });
                break;
            case "insert below":
                table.DataRange.LastRow().InsertRowsBelow(1);
                break;
            default:
                table.ShowTotalsRow = true;
                break;
        }

        Assert.AreEqual($"A1:B{belowRow - 1}", table.RangeAddress.ToString());
        AssertFills(ws, newCells, XLColor.Red);

        // The cells below the table move with the format of the row 5. The row 5 keeps its format in the other columns.
        Assert.AreEqual("Below", ws.Cell(belowRow, 1).Value);
        AssertFills(ws, $"A{belowRow}:B{belowRow}", XLColor.Blue);
        AssertFills(ws, "C5:D5", XLColor.Blue);
        AssertFills(ws, $"A{belowRow + 1}:D{belowRow + 1}", XLColor.NoColor);
        wb.SaveAs(new MemoryStream(), validate: true);
    }

    [TestCase(1)]
    [TestCase(1048573)]
    public void New_row_between_the_rows_of_a_table_has_the_format_of_the_row_above(int firstRow)
    {
        // The second table ends at the last row of the sheet, so its last data row goes out of the sheet.
        using var wb = new XLWorkbook();
        var table = CreateTable(wb, firstRow);
        var ws = table.Worksheet;
        ws.Row(firstRow + 1).Style.Fill.BackgroundColor = XLColor.Green;

        table.DataRange.Row(2).InsertRowsAbove(1);

        AssertFills(ws, $"A{firstRow + 1}:B{firstRow + 2}", XLColor.Green);
        AssertFills(ws, $"A{firstRow + 3}:B{firstRow + 3}", XLColor.NoColor);
        AssertFills(ws, $"C{firstRow + 3}:D{firstRow + 3}", XLColor.Red);
        Assert.AreEqual(3, ws.Cell(firstRow + 3, 1).Value);
        Assert.AreEqual(Math.Min(firstRow + 4, XLHelper.MaxRowNumber), table.RangeAddress.LastAddress.RowNumber);
        if (firstRow == 1)
            AssertFills(ws, "A5:B5", XLColor.Red);
    }

    /// <summary>
    /// Create a table with three data rows. The last data row is red. The row below the table is blue and has a value.
    /// </summary>
    private static IXLTable CreateTable(XLWorkbook wb, int firstRow)
    {
        var ws = wb.AddWorksheet();
        ws.Cell(firstRow, 1).InsertData(new object[] { ("A", "B"), (1, 2), (3, 4), (5, 6) });
        ws.Row(firstRow + 3).Style.Fill.BackgroundColor = XLColor.Red;
        if (firstRow + 4 <= XLHelper.MaxRowNumber)
        {
            ws.Row(firstRow + 4).Style.Fill.BackgroundColor = XLColor.Blue;
            ws.Cell(firstRow + 4, 1).Value = "Below";
        }

        return ws.Range(firstRow, 1, firstRow + 3, 2).CreateTable("Data");
    }

    /// <summary>
    /// Create a file with different formats of the last rows, columns and cells.
    /// </summary>
    private static MemoryStream CreateFile(bool hasOneEntryForLastColumns, bool isHidden = false)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Row(1048574).Style.Fill.BackgroundColor = XLColor.Red;
        ws.Row(1048575).Style.Fill.BackgroundColor = XLColor.Blue;
        ws.Row(1048572).Style.Font.Bold = true;
        ws.Cell("XFC1048574").Style.Fill.BackgroundColor = XLColor.Green;
        ws.Cell("XFB1048573").Value = 1;
        ws.Cell("XFD1048576").Value = 2;
        ws.Cell("XFC1048575").Value = 3;

        var columns = hasOneEntryForLastColumns
            ? [(16381, 16384, 1)]
            : new[] { (16381, 16381, 2), (16383, 16383, 1), (16384, 16384, 2) };
        var cols = string.Concat(columns.Select(column =>
            $"""<x:col min="{column.Item1}" max="{column.Item2}" width="{(isHidden ? 0 : 20)}" style="{column.Item3}" customWidth="1"{(isHidden ? " hidden=\"1\"" : "")}/>"""));
        var file = PackageEditor.Save(wb);
        return PackageEditor.Edit(file, "xl/worksheets/sheet1.xml", xml =>
        {
            Assert.IsTrue(xml.Contains("<x:sheetData>"));
            Assert.IsFalse(xml.Contains("<x:cols>"));
            return xml.Replace("<x:sheetData>", $"<x:cols>{cols}</x:cols><x:sheetData>");
        });
    }

    /// <summary>
    /// Load the file. The sheet, the rows and the columns get a format that one row does not have.
    /// </summary>
    private static XLWorkbook LoadWithSheetFormat(MemoryStream file)
    {
        var wb = new XLWorkbook(file);
        wb.Worksheet(1).Style.Font.Italic = true;
        wb.Worksheet(1).Row(1048574).Style.Font.Italic = false;
        return wb;
    }

    private static IEnumerable<int> GetLastLines(int lastLine) => Enumerable.Range(lastLine - LinesToCompare + 1, LinesToCompare);

    private static (XLColor Color, bool Bold, bool Italic) GetFormat(IXLCell cell)
    {
        return (cell.Style.Fill.BackgroundColor, cell.Style.Font.Bold, cell.Style.Font.Italic);
    }

    private static void AssertFills(IXLWorksheet ws, string area, XLColor expected)
    {
        foreach (var cell in ws.Range(area).Cells())
            Assert.AreEqual(expected, cell.Style.Fill.BackgroundColor, cell.Address.ToString());
    }
}
