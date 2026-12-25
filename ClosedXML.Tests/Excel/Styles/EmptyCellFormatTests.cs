using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using ClosedXML.Excel;
using ClosedXML.Excel.Formatting;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.Styles;

/// <summary>
/// An empty cell without its own format has the format of its row, column or sheet. A style change or a copy keeps the
/// other parts of this format.
/// </summary>
[TestFixture]
[Issue("238")]
public class EmptyCellFormatTests
{
    private static readonly int[] CheckedColumns = Enumerable.Range(1, 14).Append(XLHelper.MaxColumnNumber - 1).Append(XLHelper.MaxColumnNumber).ToArray();
    private static readonly int[] CheckedRows = Enumerable.Range(1, 16).Append(XLHelper.MaxRowNumber - 1).Append(XLHelper.MaxRowNumber).ToArray();

    [Test]
    public void Style_change_of_loaded_row_keeps_format_of_columns()
    {
        using var stream = CreateFile();
        using var wb = new XLWorkbook(stream);
        var ws = wb.Worksheet(1);

        ws.Row(3).Style.Font.Italic = true;

        Assert.True(ws.Cell("D3").Style.Font.Bold);
        Assert.True(ws.Cell("D3").Style.Font.Italic);
        Assert.AreEqual(20, ws.Cell("D3").Style.Font.FontSize);
        Assert.False(ws.Cell("C3").Style.Font.Bold);
        Assert.True(ws.Cell("C3").Style.Font.Italic);
        Assert.False(ws.Cell("D4").Style.Font.Italic);
    }

    [Test]
    public void Style_change_of_loaded_column_changes_cells_of_rows_with_format()
    {
        using var stream = CreateFile();
        using var wb = new XLWorkbook(stream);
        var ws = wb.Worksheet(1);

        // The file has the column E and does not have the column G.
        ws.Columns("E,G").Style.Font.Bold = true;

        foreach (var address in new[] { "E2", "G2" })
        {
            Assert.True(ws.Cell(address).Style.Font.Bold);
            Assert.True(ws.Cell(address).Style.Font.Italic);
        }

        Assert.False(ws.Cell("F2").Style.Font.Bold);
        Assert.False(ws.Cell("E4").Style.Font.Italic);
    }

    [Test]
    public void Border_of_loaded_rows_and_columns_is_visible_in_crossing_cells()
    {
        using var stream = CreateFile();
        using var wb = new XLWorkbook(stream);
        var ws = wb.Worksheet(1);

        ws.Rows("3:5").Style.Border.InsideBorder = XLBorderStyleValues.Thin;
        ws.Column("E").Style.Border.OutsideBorder = XLBorderStyleValues.Thick;

        Assert.True(ws.Cell("D3").Style.Font.Bold);
        Assert.AreEqual(XLBorderStyleValues.Thin, ws.Cell("D3").Style.Border.BottomBorder);
        Assert.AreEqual(XLBorderStyleValues.Thin, ws.Cell("D4").Style.Border.TopBorder);
        Assert.True(ws.Cell("E2").Style.Font.Italic);
        Assert.AreEqual(XLBorderStyleValues.Thick, ws.Cell("E2").Style.Border.LeftBorder);
        Assert.AreEqual(XLBorderStyleValues.Thick, ws.Cell("E3").Style.Border.RightBorder);
    }

    [Test]
    public void Style_change_makes_only_crossing_cells_with_different_format()
    {
        using var wb = new XLWorkbook();
        var ws = (XLWorksheet)wb.AddWorksheet();
        ws.Row(1).Height = 30;
        ws.Row(2).Style.Font.Italic = true;
        ws.Column(2).Width = 20;
        ws.Column(3).Style.Font.Bold = true;
        ws.Internals.ColumnsCollection.Tail = new XLColumnTail(5, 10) { FormatValue = GetFormat(wb, true, false, 11) };
        RemoveCellFormats(ws);

        // The row gets the format of the last columns, because most columns have it.
        ws.Row(1).Style.Font.FontSize = 20;
        Assert.AreEqual(new[] { "A1", "B1", "D1" }, GetCellsWithFormat(ws));

        // Row 1 already has the size, so its cell keeps the format of the row.
        RemoveCellFormats(ws);
        ws.Column(2).Style.Font.FontSize = 20;
        Assert.AreEqual(new[] { "B2" }, GetCellsWithFormat(ws));

        RemoveCellFormats(ws);
        ws.Column(3).Style.Font.FontSize = 20;
        Assert.AreEqual(new[] { "C2" }, GetCellsWithFormat(ws));
    }

    [Test]
    public void Used_cell_without_format_keeps_format_of_column()
    {
        using var wb = new XLWorkbook();
        var ws = (XLWorksheet)wb.AddWorksheet();
        ws.Cell("F1").Value = 1;
        ws.Row(1).Height = 30;
        ws.Internals.ColumnsCollection.Tail = new XLColumnTail(5, 10) { FormatValue = GetFormat(wb, true, false, 11) };
        RemoveCellFormats(ws);

        ws.Row(1).Style.Font.FontSize = 20;

        Assert.True(ws.Cell("F1").Style.Font.Bold);
        Assert.AreEqual(20, ws.Cell("F1").Style.Font.FontSize);
    }

    [Test]
    public void Random_style_changes_keep_other_parts_of_format([Range(1, 20)] int seed)
    {
        var random = new Random(seed);
        using var wb = new XLWorkbook();
        var ws = CreateRandomSheet(wb, random);
        for (var step = 0; step < 6; ++step)
        {
            var isRow = random.Next(2) == 0;
            var numbers = Enumerable.Range(1, 12).Where(_ => random.Next(4) == 0).Append(13).ToList();

            var expected = ReadFormats(ws);
            var property = random.Next(3);
            foreach (var (row, column) in expected.Keys.Where(point => numbers.Contains(isRow ? point.Row : point.Column)).ToList())
            {
                var (bold, italic, size) = expected[(row, column)];
                expected[(row, column)] = property switch
                {
                    0 => (step % 2 == 0, italic, size),
                    1 => (bold, step % 2 == 0, size),
                    _ => (bold, italic, 30 + step)
                };
            }

            var style = isRow ? ws.Rows(string.Join(",", numbers)).Style : ws.Columns(string.Join(",", numbers)).Style;
            if (property == 0)
                style.Font.Bold = step % 2 == 0;
            else if (property == 1)
                style.Font.Italic = step % 2 == 0;
            else
                style.Font.FontSize = 30 + step;

            Assert.AreEqual(expected, ReadFormats(ws), $"Step {step}");
        }
    }

    [Test]
    public void Copy_to_other_sheet_keeps_visible_format([Values] bool isOtherWorkbook, [Values("A1:D1", "1:1", "D:D", "Row", "Column")] string source)
    {
        using var wb = new XLWorkbook();
        using var otherWorkbook = new XLWorkbook();
        var ws = (XLWorksheet)wb.AddWorksheet();
        var target = (XLWorksheet)(isOtherWorkbook ? otherWorkbook : wb).AddWorksheet("Target");
        ws.Row(1).Height = 30;
        ws.Column("D").Style.Font.Bold = true;
        ws.Style.Font.FontSize = 20;
        RemoveCellFormats(ws);

        if (source == "Row")
            ws.Row(1).CopyTo(target.Row(1));
        else if (source == "Column")
            ws.Column("D").CopyTo(target.Column("D"));
        else
            ws.Range(source).CopyTo(target.Cell(source == "D:D" ? "D1" : "A1"));

        Assert.True(target.Cell("D1").Style.Font.Bold);
        Assert.AreEqual(20, target.Cell("D1").Style.Font.FontSize);
        Assert.LessOrEqual(GetCellsWithFormat(target).Count, 4);
    }

    [Test]
    public void Copy_beside_first_row_and_column_does_not_make_cell_for_each_row_or_column()
    {
        using var wb = new XLWorkbook();
        var ws = (XLWorksheet)wb.AddWorksheet();
        var target = (XLWorksheet)wb.AddWorksheet();
        ws.Style.Font.Bold = true;
        target.Column("A").Style.Font.Italic = true;

        ws.Row(1).CopyTo(target.Cell("C5"));
        ws.Column(1).CopyTo(target.Cell("D7"));

        Assert.True(target.Cell("C5").Style.Font.Bold);
        Assert.True(target.Cell(5, XLHelper.MaxColumnNumber).Style.Font.Bold);
        Assert.True(target.Cell("D7").Style.Font.Bold);
        Assert.True(target.Cell(XLHelper.MaxRowNumber, 4).Style.Font.Bold);
        foreach (var address in new[] { "A5", "B5", "D4", "D6", "C7", "E7" })
            Assert.False(target.Cell(address).Style.Font.Bold, address);

        Assert.True(target.Cell("A5").Style.Font.Italic);
        Assert.LessOrEqual(GetCellsWithFormat(target).Count, 10);
    }

    [Test]
    public void Copy_does_not_make_cells_for_same_format()
    {
        using var wb = new XLWorkbook();
        using var otherWorkbook = new XLWorkbook();
        var ws = (XLWorksheet)wb.AddWorksheet();
        ws.Cell("B2").Value = 1;

        foreach (var target in new[] { (XLWorksheet)wb.AddWorksheet(), (XLWorksheet)otherWorkbook.AddWorksheet() })
        {
            ws.Range("A1:C3").CopyTo(target.Cell("A1"));
            ws.Range("5:6").CopyTo(target.Cell("A5"));

            Assert.AreEqual(new[] { "B2" }, GetCellsWithFormat(target));
            Assert.AreEqual(0, target.Internals.RowsCollection.Count);
        }
    }

    [Test]
    public void Random_copies_to_other_sheet_keep_visible_format([Range(1, 60)] int seed)
    {
        var random = new Random(seed);
        using var wb = new XLWorkbook();
        using var otherWorkbook = new XLWorkbook();
        var ws = CreateRandomSheet(wb, random);
        var target = CreateRandomSheet(random.Next(3) == 0 ? otherWorkbook : wb, random);
        for (var step = 0; step < 3; ++step)
            AssertRandomCopy(ws, target, random);
    }

    [Test]
    [Issue("262")]
    public void Random_copies_in_same_sheet_keep_visible_format([Range(1, 60)] int seed)
    {
        var random = new Random(seed);
        using var wb = new XLWorkbook();
        for (var step = 0; step < 3; ++step)
        {
            var ws = CreateRandomSheet(wb, random);
            AssertRandomCopy(ws, ws, random);
        }
    }

    /// <summary>
    /// Copy a random range, row, column or sheet, and compare the visible formats of the target. The target area can overlap the
    /// source area in each direction.
    /// </summary>
    private static void AssertRandomCopy(XLWorksheet ws, XLWorksheet target, Random random)
    {
        var kind = random.Next(7);
        var top = random.Next(1, 6);
        var left = random.Next(1, 6);
        var bottom = top + random.Next(6);
        var right = left + random.Next(6);
        if (kind is 1 or 3)
            (left, right) = (1, XLHelper.MaxColumnNumber);

        if (kind is 2 or 3)
            (top, bottom) = (1, XLHelper.MaxRowNumber);

        if (kind == 4)
            (left, right, bottom) = (1, XLHelper.MaxColumnNumber, top);

        if (kind == 5)
            (top, bottom, right) = (1, XLHelper.MaxRowNumber, left);

        if (kind == 6)
            (top, bottom, right) = (1, XLHelper.MaxRowNumber, XLHelper.MaxColumnNumber);

        // The last cells of a copy beside the first row or column are not in the sheet. The source has only empty cells there.
        var targetRow = random.Next(1, 6);
        var targetColumn = random.Next(1, 6);
        if (kind == 4)
            targetColumn = 1;

        if (kind == 5)
            targetRow = 1;

        var source = ReadFormats(ws);
        var expected = ReadFormats(target);
        foreach (var (row, column) in expected.Keys.ToList())
        {
            var sourceRow = row - targetRow + top;
            var sourceColumn = column - targetColumn + left;
            if (row >= targetRow && sourceRow <= bottom && column >= targetColumn && sourceColumn <= right)
                expected[(row, column)] = source.TryGetValue((sourceRow, sourceColumn), out var format) ? format : ReadFormat(ws, sourceRow, sourceColumn);
        }

        var targetCell = target.Cell(targetRow, targetColumn);
        if (kind == 4 && random.Next(2) == 0)
            targetCell.CopyFrom(ws.Row(top));
        else if (kind == 4)
            ws.Row(top).CopyTo(target.Row(targetRow));
        else if (kind == 5 && random.Next(2) == 0)
            targetCell.CopyFrom(ws.Column(left));
        else if (kind == 5)
            ws.Column(left).CopyTo(target.Column(targetColumn));
        else
            ws.Range(top, left, bottom, right).CopyTo(targetCell);

        Assert.AreEqual(expected, ReadFormats(target), $"Kind {kind}, source {top},{left}:{bottom},{right}, target {targetRow},{targetColumn}");
    }

    [TestCase("D", "A1:D1", "F1", "I1", "H1", 1)]
    [TestCase("D", "A1:F9", "C1", "F5", "D5", 18, Description = "The target overlaps the source on the right.")]
    [TestCase("D", "C1:F9", "B1", "C5", "D5", 18, Description = "The target overlaps the source on the left.")]
    [TestCase("D", "A1:F9", "A3", "D11", "E11", 0, Description = "The columns of the target have the same formats.")]
    [TestCase("3", "A3:D3", "A6", "A6", "E6", 4)]
    [TestCase("3", "A1:D4", "A3", "D5", "A3", 8, Description = "The target overlaps the source below.")]
    [TestCase("3", "A2:D6", "A1", "D2", "A3", 8, Description = "The target overlaps the source above.")]
    [TestCase("3", "A1:D9", "E1", "E3", "E4", 0, Description = "The rows of the target have the same formats.")]
    [Issue("262")]
    public void Copy_in_same_sheet_keeps_format_of_rows_and_columns(string line, string source, string target, string bold, string notBold, int cellCount)
    {
        using var wb = new XLWorkbook();
        var ws = (XLWorksheet)wb.AddWorksheet();
        if (line == "D")
            ws.Column(line).Style.Font.Bold = true;
        else
            ws.Row(int.Parse(line)).Style.Font.Bold = true;

        ws.Range(source).CopyTo(ws.Cell(target));

        Assert.True(ws.Cell(bold).Style.Font.Bold);
        Assert.False(ws.Cell(notBold).Style.Font.Bold);
        Assert.AreEqual(cellCount, GetCellsWithFormat(ws).Count);
    }

    [Test]
    [Issue("262")]
    public void Copy_of_full_rows_and_columns_in_same_sheet_makes_no_cells()
    {
        using var wb = new XLWorkbook();
        var ws = (XLWorksheet)wb.AddWorksheet();
        ws.Row(3).Style.Font.Italic = true;
        ws.Row(3).CopyTo(ws.Cell("A6"));
        ws.Range("3:6").CopyTo(ws.Cell("A4"));

        var italicRows = Enumerable.Range(1, 10).Where(row => ws.Cell(row, 1).Style.Font.Italic && ws.Cell(row, XLHelper.MaxColumnNumber).Style.Font.Italic);
        Assert.AreEqual(new[] { 3, 4, 7 }, italicRows);
        Assert.IsEmpty(GetCellsWithFormat(ws));

        ws = (XLWorksheet)wb.AddWorksheet();
        ws.Column("C").Style.Font.Bold = true;
        ws.Column("C").CopyTo(ws.Cell("F1"));
        ws.Range("C:F").CopyTo(ws.Cell("D1"));

        var boldColumns = Enumerable.Range(1, 10).Where(column => ws.Cell(1, column).Style.Font.Bold && ws.Cell(XLHelper.MaxRowNumber, column).Style.Font.Bold);
        Assert.AreEqual(new[] { 3, 4, 7 }, boldColumns);
        Assert.IsEmpty(GetCellsWithFormat(ws));
    }

    [Test]
    [Issue("262")]
    public void Copy_of_sheet_to_its_own_cells_changes_no_format()
    {
        using var wb = new XLWorkbook();
        var ws = (XLWorksheet)wb.AddWorksheet();
        ws.Cell("B2").Value = 1;
        ws.Column("XFD").Style.Font.Bold = true;

        ws.AsRange().CopyTo(ws.Cell("A1"));

        Assert.AreEqual(1, ws.Cell("B2").Value);
        Assert.False(ws.Cell("A1").Style.Font.Bold);
        Assert.False(ws.Style.Font.Bold);
        Assert.True(ws.Cell("XFD1").Style.Font.Bold);
        Assert.AreEqual(1, ws.Internals.ColumnsCollection.Count);
    }

    [Test]
    [Issue("262")]
    public void Copy_from_row_or_column_clears_target([Values] bool isRow, [Values] bool isSameSheet)
    {
        using var wb = new XLWorkbook();
        var ws = (XLWorksheet)wb.AddWorksheet();
        var target = isSameSheet ? ws : (XLWorksheet)wb.AddWorksheet();
        if (isRow)
            ws.Column("D").Style.Font.Bold = true;
        else
            ws.Row(4).Style.Font.Bold = true;

        var valueCell = target.Cell(isRow ? "B7" : "G2");
        var formatCell = target.Cell(isRow ? "D7" : "G4");
        valueCell.Value = 7;
        valueCell.CreateComment().AddText("Text");
        formatCell.Style.Fill.BackgroundColor = XLColor.Red;
        formatCell.Style.Font.Bold = false;
        target.Range(isRow ? "E7:F7" : "G5:G6").Merge();

        if (isRow)
            target.Cell("A7").CopyFrom(ws.Row(1));
        else
            target.Cell("G1").CopyFrom(ws.Column("A"));

        Assert.True(valueCell.Value.IsBlank);
        Assert.False(valueCell.HasComment);
        Assert.True(formatCell.Style.Font.Bold);
        Assert.AreEqual(XLFillPatternValues.None, formatCell.Style.Fill.PatternType);
        Assert.IsEmpty(target.MergedRanges);
    }

    [Test]
    [Issue("262")]
    public void Style_change_of_loaded_row_keeps_format_of_last_columns()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = 1;
        ws.Column("E").Style.Font.Bold = true;
        using var saved = PackageEditor.Save(wb);
        using var stream = PackageEditor.Edit(saved, "xl/worksheets/sheet1.xml", text =>
            Regex.Replace(text, "<x:cols>.*</x:cols>", "<x:cols><x:col min=\"5\" max=\"16384\" hidden=\"1\" style=\"1\" /></x:cols>"));
        using var loaded = new XLWorkbook(stream);
        var sheet = (XLWorksheet)loaded.Worksheet(1);
        Assert.AreEqual(5, sheet.Internals.ColumnsCollection.Tail.FirstColumn);
        Assert.IsEmpty(sheet.Internals.ColumnsCollection);

        sheet.Row(1).Style.Font.Italic = true;

        // The cell A1 has a value. The format of the row makes the cells B1:D1 necessary.
        Assert.AreEqual(new[] { "A1", "B1", "C1", "D1" }, GetCellsWithFormat(sheet));
        using var savedAgain = PackageEditor.Save(loaded);
        using var loadedAgain = new XLWorkbook(savedAgain);
        foreach (var checkedSheet in new[] { sheet, (XLWorksheet)loadedAgain.Worksheet(1) })
        {
            foreach (var column in CheckedColumns)
            {
                Assert.AreEqual((column >= 5, true, 11), ReadFormat(checkedSheet, 1, column), $"Column {column}");
                Assert.AreEqual((column >= 5, false, 11), ReadFormat(checkedSheet, 2, column), $"Column {column}");
            }
        }
    }

    [TestCase(257, 256, true)]
    [TestCase(258, 0, false, Description = "Each row would get too many cells.")]
    [TestCase(16128, 0, false, Description = "Each row would get too many cells.")]
    [TestCase(16129, 256, true)]
    [TestCase(16384, 1, true)]
    [TestCase(1, 0, true)]
    [Issue("262")]
    public void Style_change_of_row_makes_few_cells_for_format_of_last_columns(int firstColumn, int cellCount, bool isBold)
    {
        using var wb = new XLWorkbook();
        var ws = (XLWorksheet)wb.AddWorksheet();
        ws.Internals.ColumnsCollection.Tail = new XLColumnTail(firstColumn, 10) { FormatValue = GetFormat(wb, true, false, 11) };

        ws.Row(2).Style.Font.Italic = true;

        Assert.AreEqual(cellCount, GetCellsWithFormat(ws).Count);
        Assert.AreEqual((isBold, true, 11), ReadFormat(ws, 2, firstColumn));
        Assert.AreEqual((isBold, true, 11), ReadFormat(ws, 2, XLHelper.MaxColumnNumber));
        if (firstColumn > 1)
            Assert.AreEqual((false, true, 11), ReadFormat(ws, 2, firstColumn - 1));
    }

    [Test]
    [Issue("262")]
    public void Style_change_of_row_counts_cells_and_not_columns_before_last_columns()
    {
        using var wb = new XLWorkbook();
        var sheet = wb.AddWorksheet();
        sheet.Column("B").Style.Font.Bold = true;
        sheet.Row(1).Height = 30;
        RemoveCellFormats((XLWorksheet)sheet);
        using var saved = PackageEditor.Save(wb);
        using var stream = PackageEditor.Edit(saved, "xl/worksheets/sheet1.xml", text =>
            Regex.Replace(text, "<x:cols>.*</x:cols>", "<x:cols><x:col min=\"2\" max=\"300\" style=\"1\" /><x:col min=\"301\" max=\"16384\" hidden=\"1\" style=\"1\" /></x:cols>"));
        using var loaded = new XLWorkbook(stream);
        var ws = (XLWorksheet)loaded.Worksheet(1);
        Assert.AreEqual(299, ws.Internals.ColumnsCollection.Count);
        Assert.AreEqual(301, ws.Internals.ColumnsCollection.Tail.FirstColumn);
        Assert.IsEmpty(GetCellsWithFormat(ws));

        ws.Row(1).Style.Font.Italic = true;

        Assert.AreEqual(new[] { "A1" }, GetCellsWithFormat(ws));
        Assert.AreEqual((false, true, 11), ReadFormat(ws, 1, 1));
        foreach (var column in new[] { 2, 300, 301, XLHelper.MaxColumnNumber })
            Assert.AreEqual((true, true, 11), ReadFormat(ws, 1, column), $"Column {column}");
    }

    [TestCase(301, 300, true, Description = "Without the format of the last columns, the row needs the same number of cells.")]
    [TestCase(302, 300, false, Description = "The column without an object needs one more cell.")]
    [Issue("262")]
    public void Style_change_of_row_keeps_format_of_last_columns_without_more_cells(int firstColumn, int cellCount, bool isBold)
    {
        using var wb = new XLWorkbook();
        var ws = (XLWorksheet)wb.AddWorksheet();
        ws.Columns(1, 300).Style.Font.FontSize = 20;
        ws.Internals.ColumnsCollection.Tail = new XLColumnTail(firstColumn, 10) { FormatValue = GetFormat(wb, true, false, 11) };

        ws.Row(1).Style.Font.Italic = true;

        Assert.AreEqual(cellCount, GetCellsWithFormat(ws).Count);
        Assert.AreEqual((false, true, 20), ReadFormat(ws, 1, 300));
        Assert.AreEqual((isBold, true, 11), ReadFormat(ws, 1, firstColumn));
    }

    [Test]
    [Issue("262")]
    public void Copy_to_row_or_column_with_part_of_array_formula_changes_nothing([Values] bool isRow)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Range("D4:E5").FormulaArrayA1 = "2+5";
        ws.Row(1).Height = 50;
        ws.Row(1).Style.Font.Bold = true;
        ws.Column(1).Width = 50;
        ws.Column(1).Style.Font.Bold = true;

        Assert.Throws<InvalidOperationException>(() =>
        {
            if (isRow)
                ws.Row(1).CopyTo(ws.Row(4));
            else
                ws.Column(1).CopyTo(ws.Column(4));
        });

        Assert.AreNotEqual(50, ws.Row(4).Height);
        Assert.AreNotEqual(50, ws.Column(4).Width);
        Assert.False(ws.Cell("D4").Style.Font.Bold);
        Assert.True(ws.Cell("D4").HasArrayFormula);
    }

    [Test]
    [Issue("262")]
    public void Style_change_of_rows_uses_columns_of_each_sheet()
    {
        using var wb = new XLWorkbook();
        var ws = (XLWorksheet)wb.AddWorksheet();
        ws.Internals.ColumnsCollection.Tail = new XLColumnTail(3, 10) { FormatValue = GetFormat(wb, true, false, 11) };
        ws.Column("B").Width = 20;
        ws.Column("F").Style.Font.FontSize = 20;
        ws.Row(2).Style.Font.FontSize = 30;
        RemoveCellFormats(ws);

        ws.Rows("1:3").Style.Font.Italic = true;

        foreach (var row in new[] { 1, 3 })
        {
            Assert.AreEqual((false, true, 11), ReadFormat(ws, row, 2));
            Assert.AreEqual((true, true, 11), ReadFormat(ws, row, 3));
            Assert.AreEqual((true, true, 20), ReadFormat(ws, row, 6));
        }

        // A row with a format gets no cells.
        Assert.AreEqual(new[] { "A1", "B1", "F1", "A3", "B3", "F3" }, GetCellsWithFormat(ws));
    }

    [TestCase("degree=\"90\"")]
    [TestCase("type=\"path\" left=\"0.5\" right=\"0.5\"")]
    [Issue("262")]
    public void Copy_does_not_make_cells_for_equal_gradient_fill_of_loaded_file(string attributes)
    {
        const string firstStop = "<stop position=\"0\"><color rgb=\"FF92D050\"/></stop>";
        const string lastStop = "<stop position=\"1\"><color theme=\"4\" tint=\"0.5\"/></stop>";
        using var firstFile = CreateFileWithGradient(attributes, firstStop + lastStop);
        using var secondFile = CreateFileWithGradient(attributes, lastStop + firstStop);
        using var wb = new XLWorkbook(firstFile);
        using var otherWorkbook = new XLWorkbook(secondFile);
        var ws = (XLWorksheet)wb.Worksheet(1);
        var target = (XLWorksheet)otherWorkbook.Worksheet(1);
        var fillCount = otherWorkbook.Styles.Fills.Count;
        Assert.Null(ws.Internals.ColumnsCollection.GetFormat(4).Fill.Pattern);
        Assert.Null(target.Internals.ColumnsCollection.GetFormat(4).Fill.Pattern);

        ws.Range("A1:D1000").CopyTo(target.Cell("A1"));

        Assert.IsEmpty(GetCellsWithFormat(target));
        Assert.AreEqual(fillCount, otherWorkbook.Styles.Fills.Count);

        using var saved = PackageEditor.Save(otherWorkbook);
        using var loaded = new XLWorkbook(saved);
        Assert.AreEqual(ws.Internals.ColumnsCollection.GetFormat(4).Fill, ((XLWorksheet)loaded.Worksheet(1)).Internals.ColumnsCollection.GetFormat(4).Fill);
    }

    private static MemoryStream CreateFileWithGradient(string attributes, string stops)
    {
        using var wb = new XLWorkbook();
        wb.AddWorksheet().Column("D").Style.Fill.BackgroundColor = XLColor.Red;
        return PackageEditor.Edit(PackageEditor.Save(wb), "xl/styles.xml", text =>
        {
            var changed = Regex.Replace(text, "<patternFill patternType=\"solid\">.*?</patternFill>", $"<gradientFill {attributes}>{stops}</gradientFill>");
            Assert.AreNotEqual(text, changed);
            return changed;
        });
    }

    [Test]
    public void Copy_of_full_sheet_does_not_make_cells_in_new_rows([Values] bool hasBoldColumn)
    {
        using var wb = new XLWorkbook();
        using var otherWorkbook = new XLWorkbook();
        var ws = (XLWorksheet)wb.AddWorksheet();
        var target = (XLWorksheet)otherWorkbook.AddWorksheet();
        ws.Style.Font.FontSize = 20;
        if (hasBoldColumn)
            ws.Column("D").Style.Font.Bold = true;

        ws.AsRange().CopyTo(target.Cell("A1"));
        target.Row(3).Height = 30;
        target.Row(3).Style.Font.Italic = true;

        Assert.AreEqual(hasBoldColumn ? new[] { "D3" } : Array.Empty<string>(), GetCellsWithFormat(target));
        Assert.AreEqual(hasBoldColumn ? 1 : 0, target.Internals.ColumnsCollection.Count);
        Assert.AreEqual((hasBoldColumn, true, 20), ReadFormat(target, 3, 4));
        Assert.AreEqual((false, true, 20), ReadFormat(target, 3, XLHelper.MaxColumnNumber));
        Assert.AreEqual((false, false, 20), ReadFormat(target, XLHelper.MaxRowNumber, 1));
    }

    [Test]
    public void Copy_of_last_columns_sets_one_format_for_columns_without_object()
    {
        using var wb = new XLWorkbook();
        var ws = (XLWorksheet)wb.AddWorksheet();
        var target = (XLWorksheet)wb.AddWorksheet();
        ws.Style.Font.Bold = true;
        target.Column("F").Width = 30;

        ws.Range("C:XFD").CopyTo(target.Cell("C1"));

        var columns = target.Internals.ColumnsCollection;
        Assert.AreEqual(1, columns.Count);
        Assert.AreEqual(3, columns.Tail.FirstColumn);
        Assert.AreEqual(target.ColumnWidth, columns.Tail.Width);
        Assert.AreEqual(30, target.Column("F").Width);
        Assert.IsEmpty(GetCellsWithFormat(target));

        using var saved = PackageEditor.Save(wb);
        using var loaded = new XLWorkbook(saved);
        foreach (var sheet in new[] { target, (XLWorksheet)loaded.Worksheet(2) })
        {
            Assert.False(ReadFormat(sheet, 1, 2).Bold);
            Assert.True(ReadFormat(sheet, 1, 3).Bold);
            Assert.True(ReadFormat(sheet, 1, 6).Bold);
            Assert.True(ReadFormat(sheet, 1, XLHelper.MaxColumnNumber).Bold);
        }
    }

    [TestCase("C:XFD", "C1", 2, 5, Description = "The tail starts after the first copied column.")]
    [TestCase("H:XFD", "H1", 3, 8, Description = "The tail starts before the first copied column.")]
    public void Copy_of_last_columns_keeps_other_properties_of_target_columns(string source, string address, int columnCount, int firstTailColumn)
    {
        using var wb = new XLWorkbook();
        var ws = (XLWorksheet)wb.AddWorksheet();
        var target = (XLWorksheet)wb.AddWorksheet();
        ws.Style.Font.Bold = true;
        target.Internals.ColumnsCollection.Tail = new XLColumnTail(5, 25)
        {
            IsHidden = true,
            Collapsed = true,
            OutlineLevel = 2,
            FormatValue = GetFormat(wb, false, true, 11)
        };

        ws.Range(source).CopyTo(target.Cell(address));

        var tail = target.Internals.ColumnsCollection.Tail;
        Assert.AreEqual(columnCount, target.Internals.ColumnsCollection.Count);
        Assert.AreEqual((firstTailColumn, 25, true, true, 2), (tail.FirstColumn, tail.Width, tail.IsHidden, tail.Collapsed, tail.OutlineLevel));
        Assert.IsEmpty(GetCellsWithFormat(target));
        for (var column = 1; column <= 9; ++column)
        {
            var isCopied = column >= target.Cell(address).Address.ColumnNumber;
            Assert.AreEqual((isCopied, !isCopied && column >= 5, 11), ReadFormat(target, 1, column), $"Column {column}");
            Assert.AreEqual(column >= 5, target.Column(column).IsHidden, $"Column {column}");
        }
    }

    [Test]
    public void Copy_of_full_columns_keeps_format_of_rows_above()
    {
        using var wb = new XLWorkbook();
        var ws = (XLWorksheet)wb.AddWorksheet();
        var target = (XLWorksheet)wb.AddWorksheet();
        ws.Style.Font.Bold = true;

        ws.AsRange().CopyTo(target.Cell("A2"));

        Assert.False(target.Cell("A1").Style.Font.Bold);
        Assert.False(target.Cell("XFD1").Style.Font.Bold);
        Assert.True(target.Cell("A2").Style.Font.Bold);
        Assert.True(target.Cell("XFD1048576").Style.Font.Bold);
        Assert.IsEmpty(GetCellsWithFormat(target));
    }

    [Test]
    public void Copy_does_not_make_cells_for_equal_font_of_loaded_file()
    {
        using var wb = new XLWorkbook();
        var ws = (XLWorksheet)wb.AddWorksheet();
        ws.Column("C").Style.Font.Bold = true;
        using var saved = PackageEditor.Save(wb);

        // The file has each font two times. The formats of the cells use the second one. They do not have the attribute that
        // marks a font as different from the cell style, so they are not equal to the copied formats.
        const string fontCount = "fonts count=\"";
        using var stream = PackageEditor.Edit(saved, "xl/styles.xml", text =>
        {
            var start = text.IndexOf('>', text.IndexOf("<fonts", StringComparison.Ordinal)) + 1;
            var end = text.IndexOf("</fonts>", StringComparison.Ordinal);
            var fonts = text[start..end];
            var count = Regex.Matches(fonts, "<font>").Count;
            Assert.Greater(count, 1);
            var cellFormats = text.IndexOf("<cellXfs", StringComparison.Ordinal);
            return Regex.Replace(text[..end], fontCount + "\\d+", fontCount + 2 * count) + fonts + text[end..cellFormats] +
                   Regex.Replace(text[cellFormats..], "fontId=\"(\\d+)\"", match => $"fontId=\"{int.Parse(match.Groups[1].Value) + count}\"")
                       .Replace("applyFont=\"1\"", "applyFont=\"0\"");
        });
        using var loaded = new XLWorkbook(stream);
        var target = (XLWorksheet)loaded.Worksheet(1);
        Assert.True(target.Cell("C1").Style.Font.Bold);

        ws.Range("A1:D3").CopyTo(target.Cell("A1"));

        Assert.IsEmpty(GetCellsWithFormat(target));
    }

    /// <summary>
    /// Create a file with an italic row 2, the bold column D and the rows and columns without a format 3 and E. The
    /// sheet has the font size 20.
    /// </summary>
    private static MemoryStream CreateFile()
    {
        using var wb = new XLWorkbook();
        var ws = (XLWorksheet)wb.AddWorksheet();
        ws.Style.Font.FontSize = 20;
        ws.Row(2).Style.Font.Italic = true;
        ws.Row(3).Height = 30;
        ws.Column("D").Style.Font.Bold = true;
        ws.Column("E").Width = 20;
        RemoveCellFormats(ws);
        return PackageEditor.Save(wb);
    }

    /// <summary>
    /// The load of a file does not give a format to the cells where a row and a column cross.
    /// </summary>
    private static void RemoveCellFormats(XLWorksheet ws)
    {
        ws.Internals.CellsCollection.FormatSlice.Clear(Area.Full);
    }

    private static List<string> GetCellsWithFormat(XLWorksheet ws)
    {
        var addresses = new List<string>();
        using var points = ws.Internals.CellsCollection.FormatSlice.GetEnumerator(Area.Full);
        while (points.MoveNext())
            addresses.Add(XLHelper.GetColumnLetterFromNumber(points.Current.Column) + points.Current.Row);

        return addresses;
    }

    private static XLWorksheet CreateRandomSheet(XLWorkbook wb, Random random)
    {
        var ws = (XLWorksheet)wb.AddWorksheet();
        ws.FormatValue = GetRandomFormat();
        for (var i = 1; i <= 12; ++i)
        {
            if (random.Next(2) == 0)
                ws.Row(i).FormatValue = GetRandomFormat();

            if (random.Next(2) == 0)
                ws.Column(i).FormatValue = GetRandomFormat();
        }

        if (random.Next(2) == 0)
            ws.Internals.ColumnsCollection.Tail = new XLColumnTail(random.Next(13, 16), 10) { FormatValue = GetRandomFormat() };

        RemoveCellFormats(ws);
        for (var i = 0; i < 12; ++i)
        {
            var cell = (XLCell)ws.Cell(random.Next(1, 13), random.Next(1, 13));
            cell.FormatValue = GetRandomFormat();
            if (random.Next(2) == 0)
                cell.Value = i;
        }

        return ws;

        XLCellFormatValue GetRandomFormat()
        {
            return random.Next(3) == 0 ? null : GetFormat(wb, random.Next(2) == 0, random.Next(2) == 0, random.Next(2) == 0 ? 11 : 20);
        }
    }

    private static XLCellFormatValue GetFormat(XLWorkbook wb, bool bold, bool italic, double size)
    {
        var styles = wb.Styles;
        var font = styles.GetRegisteredFontFormat(styles.DefaultCellFormat.Font, font => font with { Bold = bold, Italic = italic, Size = XLFontSize.FromPoints(size) });
        return styles.GetRegisteredCellFormat(styles.DefaultCellFormat, format => format with { Font = font });
    }

    private static Dictionary<(int Row, int Column), (bool Bold, bool Italic, double Size)> ReadFormats(XLWorksheet ws)
    {
        return CheckedRows
            .SelectMany(row => CheckedColumns.Select(column => (row, column)))
            .ToDictionary(point => point, point => ReadFormat(ws, point.row, point.column));
    }

    private static (bool Bold, bool Italic, double Size) ReadFormat(XLWorksheet ws, int row, int column)
    {
        var font = ws.Cell(row, column).Style.Font;
        return (font.Bold, font.Italic, font.FontSize);
    }
}
