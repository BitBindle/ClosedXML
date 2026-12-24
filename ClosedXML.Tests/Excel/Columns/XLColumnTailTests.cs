using System;
using System.IO;
using System.Linq;
using System.Xml.Linq;
using ClosedXML.Excel;
using DocumentFormat.OpenXml.Packaging;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.Columns;

/// <summary>
/// Tests of a column span that ends at the last column of the sheet.
/// </summary>
[Issue("178")]
internal class XLColumnTailTests
{
    private const string Sheet = "xl/worksheets/sheet1.xml";
    private const string HiddenTail = """<col min="5" max="16384" width="0" hidden="1" customWidth="1"/>""";

    [TestCase("""<col min="5" max="16384" width="0" hidden="1" customWidth="1"/>""", "5-16384 w=0 s=0 hidden")]
    [TestCase("""<col min="1" max="1" width="20" customWidth="1"/><col min="5" max="16384" width="0" hidden="1" customWidth="1"/>""", "1-1 w=20 s=0|5-16384 w=0 s=0 hidden")]
    [TestCase("""<col min="1" max="4" width="0" hidden="1" customWidth="1"/><col min="5" max="16384" width="0" hidden="1" customWidth="1"/>""", "1-16384 w=0 s=0 hidden")]
    [TestCase("""<col min="1" max="16384" width="0" hidden="1" customWidth="1"/>""", "1-16384 w=0 s=0 hidden")]
    [TestCase("""<col min="5" max="16384" width="12" style="1" customWidth="1"/>""", "5-16384 w=12 s=1")]
    [TestCase("""<col min="5" max="16384" width="12" customWidth="1" outlineLevel="2" collapsed="1"/>""", "5-16384 w=12 s=0 level=2 collapsed")]
    [TestCase("""<col min="16384" max="16384" width="12" hidden="1" customWidth="1"/>""", "16384-16384 w=12 s=0 hidden")]
    [TestCase("""<col min="2" max="3" width="12" hidden="1" customWidth="1"/>""", "1-1 w=9.140625 s=0|2-3 w=12 s=0 hidden")]
    [TestCase("""<col min="1" max="4" width="20" customWidth="1"/><col min="5" max="16384" width="12" style="1" customWidth="1"/>""", "1-4 w=20 s=0|5-16384 w=12 s=1")]
    [TestCase("""<col min="1" max="4" width="20" customWidth="1"/><col min="5" max="16384" width="12" style="1" hidden="1" customWidth="1"/>""", "1-4 w=20 s=0|5-16384 w=12 s=1 hidden")]
    public void Load_and_save_keep_spans(string cols, string expected)
    {
        using var file = CreateFile(cols);

        // The second save starts from the package of the first save.
        using var wb = new XLWorkbook(file);
        using var firstSave = PackageEditor.Save(wb);
        Assert.AreEqual(expected, ReadColumns(firstSave));
        using var secondSave = PackageEditor.Save(wb);
        Assert.AreEqual(expected, ReadColumns(secondSave));

        using var reloaded = new XLWorkbook(firstSave);
        using var saveAfterLoad = PackageEditor.Save(reloaded);
        Assert.AreEqual(expected, ReadColumns(saveAfterLoad));
    }

    [Test]
    public void Load_and_save_keep_tail_of_empty_sheet()
    {
        using var file = CreateFile(HiddenTail, withValue: false);
        using var wb = new XLWorkbook(file);
        using var saved = PackageEditor.Save(wb);
        Assert.AreEqual("5-16384 w=0 s=0 hidden", ReadColumns(saved));
    }

    [Test]
    public void Load_and_save_keep_best_fit_of_tail()
    {
        using var file = CreateFile("""<col min="5" max="16384" width="12" bestFit="1" phonetic="1"/>""");
        using var wb = new XLWorkbook(file);
        using var saved = PackageEditor.Save(wb);
        Assert.AreEqual("""<col min="5" max="16384" width="12" style="0" bestFit="1" customWidth="1" phonetic="1" />""", PackageEditor.ReadElements(saved, Sheet, "col").Single());
    }

    [Test]
    public void Tail_does_not_create_columns_or_change_sheet_width()
    {
        using var file = CreateFile(HiddenTail);
        using var wb = new XLWorkbook(file);
        var ws = (XLWorksheet)wb.Worksheet(1);

        using var newWb = new XLWorkbook();
        Assert.AreEqual(newWb.AddWorksheet().ColumnWidth, ws.ColumnWidth);
        Assert.AreEqual(0, ws.Internals.ColumnsCollection.Count);
        Assert.False(ws.Column(4).IsHidden);
        Assert.True(ws.Column(5).IsHidden);
        Assert.True(ws.Column(16384).IsHidden);
        Assert.AreEqual(3, ws.Internals.ColumnsCollection.Count);
    }

    [Test]
    public void Width_of_last_span_is_sheet_width_when_spans_cover_all_columns()
    {
        using var file = CreateFile("""<col min="1" max="2" width="20"/><col min="3" max="16384" width="12"/>""");
        using var wb = new XLWorkbook(file);
        var ws = wb.Worksheet(1);
        Assert.AreEqual(12, ws.ColumnWidth + 0.710625, 0.0001);
        ws.ColumnWidth += 1;
        using var saved = PackageEditor.Save((XLWorkbook)wb);
        Assert.AreEqual("1-2 w=20 s=0|3-16384 w=13 s=0", ReadColumns(saved));
    }

    [Test]
    public void Column_of_tail_can_change()
    {
        using var file = CreateFile("""<col min="5" max="16384" width="12" style="1" hidden="1" customWidth="1" outlineLevel="3"/>""");
        using var wb = new XLWorkbook(file);
        var ws = wb.Worksheet(1);

        Assert.AreEqual(XLColor.Red, ws.Cell("G7").Style.Fill.BackgroundColor);
        Assert.AreEqual(XLColor.Red, ws.Column("H").Style.Fill.BackgroundColor);
        Assert.AreEqual(3, ws.Column("H").OutlineLevel);
        ws.Column("H").Unhide();
        ws.Range("J1:J2").Style.Font.Bold = true;
        Assert.AreEqual(XLColor.Red, ws.Cell("J2").Style.Fill.BackgroundColor);

        using var saved = PackageEditor.Save((XLWorkbook)wb);
        Assert.AreEqual("1-4 w=9.140625 s=0|5-7 w=12 s=1 hidden level=3|8-8 w=12 s=1 level=3|9-16384 w=12 s=1 hidden level=3", ReadColumns(saved));
    }

    [Test]
    public void Column_after_start_of_tail_can_change_before_other_columns()
    {
        using var file = CreateFile(HiddenTail);
        using var wb = new XLWorkbook(file);
        wb.Worksheet(1).Column(8).Unhide().Width = 10 - 0.710625;
        wb.Worksheet(1).Column(10).Hide();
        using var saved = PackageEditor.Save(wb);
        Assert.AreEqual("1-4 w=9.140625 s=0|5-7 w=0 s=0 hidden|8-8 w=10 s=0|9-16384 w=0 s=0 hidden", ReadColumns(saved));
    }

    [Test]
    public void Insert_and_delete_move_tail()
    {
        using var file = CreateFile(HiddenTail);
        using var wb = new XLWorkbook(file);
        var ws = wb.Worksheet(1);

        ws.Column(2).InsertColumnsAfter(3);
        Assert.False(ws.Column(7).IsHidden);
        Assert.True(ws.Column(8).IsHidden);

        ws.Columns(1, 4).Delete();
        Assert.False(ws.Column(3).IsHidden);
        Assert.True(ws.Column(4).IsHidden);

        // A deleted column in the tail does not move the start of the tail.
        ws.Column(6).Delete();
        Assert.True(ws.Column(4).IsHidden);
        Assert.False(ws.Column(3).IsHidden);

        ws.Column(1).InsertColumnsBefore(1);
        using var saved = PackageEditor.Save((XLWorkbook)wb);
        Assert.AreEqual("5-16384 hidden", string.Join('|', ReadColumns(saved).Split('|').Where(c => c.EndsWith("hidden")).Select(c => c.Replace("w=0 s=0 ", ""))));
    }

    [Test]
    public void Insert_and_delete_can_remove_tail()
    {
        using var file = CreateFile("""<col min="16383" max="16384" width="0" hidden="1" outlineLevel="1"/>""");
        using var wb = new XLWorkbook(file);
        var ws = (XLWorksheet)wb.Worksheet(1);
        ws.Column(1).InsertColumnsBefore(1);
        Assert.AreEqual(16384, ws.Internals.ColumnsCollection.Tail.FirstColumn);
        ws.Column(1).InsertColumnsBefore(1);
        Assert.Null(ws.Internals.ColumnsCollection.Tail);
        Assert.AreEqual(0, ws.GetMaxColumnOutline());

        file.Position = 0;
        using var other = new XLWorkbook(file);
        ws = (XLWorksheet)other.Worksheet(1);
        ws.Column(1).InsertColumnsBefore(1);
        ws.Column(16384).Delete();
        Assert.Null(ws.Internals.ColumnsCollection.Tail);
    }

    [Test]
    public void Delete_of_column_removes_its_span_from_file()
    {
        // The package still has the span of column D, after column C has its properties.
        using var file = CreateFile("""<col min="4" max="4" width="30" hidden="1" customWidth="1"/>""");
        using var wb = new XLWorkbook(file);
        wb.Worksheet(1).Column(1).Delete();
        using var saved = PackageEditor.Save(wb);
        Assert.AreEqual("1-2 w=9.140625 s=0|3-3 w=30 s=0 hidden", ReadColumns(saved));
    }

    [Test]
    public void All_columns_include_tail()
    {
        using var file = CreateFile("""<col min="5" max="16384" width="12" style="1" customWidth="1" outlineLevel="1"/>""");
        using var wb = new XLWorkbook(file);
        var ws = (XLWorksheet)wb.Worksheet(1);
        var tail = ws.Internals.ColumnsCollection.Tail;

        ws.Columns().Hide();
        Assert.True(tail.IsHidden);
        ws.Columns().Unhide();
        Assert.False(tail.IsHidden);
        ws.Columns().Width = 30;
        Assert.AreEqual(30, tail.Width);
        ws.Columns().Group();
        Assert.AreEqual((2, false), (tail.OutlineLevel, tail.Collapsed));
        ws.Columns().Group(5, true);
        Assert.AreEqual((5, true), (tail.OutlineLevel, tail.Collapsed));
        ws.Columns().Ungroup();
        Assert.AreEqual(4, tail.OutlineLevel);
        ws.Columns().Expand();
        Assert.AreEqual((false, false), (tail.IsHidden, tail.Collapsed));
        ws.Columns().Collapse();
        Assert.AreEqual((true, true), (tail.IsHidden, tail.Collapsed));
        ws.ExpandColumns(4);
        Assert.AreEqual((false, false), (tail.IsHidden, tail.Collapsed));
        ws.CollapseColumns(4);
        Assert.AreEqual((true, true), (tail.IsHidden, tail.Collapsed));
        ws.Columns().Ungroup(true);
        Assert.AreEqual((0, 0), (ws.GetMaxColumnOutline(), tail.OutlineLevel));

        ws.Style.Font.Bold = true;
        Assert.True(ws.Cell("F3").Style.Font.Bold);
        Assert.AreEqual(XLColor.Red, ws.Cell("F3").Style.Fill.BackgroundColor);
        Assert.AreNotEqual(XLColor.Red, ws.Cell("D3").Style.Fill.BackgroundColor);

        ws.Columns().Delete();
        Assert.False(ws.Column(5).IsHidden);
        using var saved = PackageEditor.Save(wb);
        StringAssert.DoesNotContain("hidden", ReadColumns(saved));
    }

    [TestCase(-1)]
    [TestCase(9)]
    public void Group_of_all_columns_checks_outline_level(int outlineLevel)
    {
        using var file = CreateFile(HiddenTail, withValue: false);
        using var wb = new XLWorkbook(file);
        Assert.Throws<ArgumentOutOfRangeException>(() => wb.Worksheet(1).Columns().Group(outlineLevel));
    }

    [Test]
    public void Copy_of_sheet_keeps_tail()
    {
        using var file = CreateFile("""<col min="5" max="16384" width="12" style="1" hidden="1" customWidth="1" outlineLevel="2"/>""");
        using var wb = new XLWorkbook(file);
        using var target = new XLWorkbook();
        wb.Worksheet(1).CopyTo(target, "Copy");
        using var saved = PackageEditor.Save(target);
        Assert.AreEqual("5-16384 w=12 s=1 hidden level=2", ReadColumns(saved));

        using var reloaded = new XLWorkbook(saved);
        Assert.AreEqual(XLColor.Red, reloaded.Worksheet(1).Cell("XFD1").Style.Fill.BackgroundColor);
    }

    [Test]
    public void Sheet_format_is_between_last_column_and_tail()
    {
        using var file = CreateFile(HiddenTail);
        using var wb = new XLWorkbook(file);
        var ws = wb.Worksheet(1);
        ws.Column(2).Width = 20 - 0.710625;
        ws.Style.Fill.BackgroundColor = XLColor.Blue;
        using var saved = PackageEditor.Save((XLWorkbook)wb);
        Assert.AreEqual("1-1 w=9.140625 s=1|2-2 w=20 s=1|3-4 w=9.140625 s=1|5-16384 w=0 s=1 hidden", ReadColumns(saved));
    }

    [TestCase("""<col min="5" max="16384" width="12" style="1"/>""")]
    [TestCase("""<col min="7" max="7" width="12" style="1"/>""")]
    [TestCase("""<col min="1" max="16384" width="12" style="1"/>""")]
    public void Load_and_save_keep_blank_cell_with_other_format_than_column(string cols)
    {
        const string row = """<row r="1"><c r="G1" s="0"/></row><row r="2"><c r="G2" s="1"/></row>""";
        using var file = CreateFile(cols, rows: row);
        using var wb = new XLWorkbook(file);
        using var saved = PackageEditor.Save(wb);

        // The cell G2 has the format of its column, so the file does not need it.
        Assert.AreEqual(new[] { "G1 0" }, ReadCells(saved));

        using var reloaded = new XLWorkbook(saved);
        Assert.AreNotEqual(XLColor.Red, reloaded.Worksheet(1).Cell("G1").Style.Fill.BackgroundColor);
        Assert.AreEqual(XLColor.Red, reloaded.Worksheet(1).Cell("G3").Style.Fill.BackgroundColor);
    }

    [Test]
    public void Save_does_not_write_blank_cell_with_format_of_column_or_row()
    {
        const string rows = """<row r="1"><c r="B1" s="0"/></row><row r="2" s="1" customFormat="1"><c r="B2" s="1"/><c r="G2" s="1"/></row>""";
        using var file = CreateFile("""<col min="5" max="16384" width="12" style="1"/>""", rows: rows);
        using var wb = new XLWorkbook(file);
        using var saved = PackageEditor.Save(wb);
        Assert.IsEmpty(ReadCells(saved));
    }

    [Test]
    public void Blank_cell_of_formatted_sheet_keeps_other_format()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Style.Fill.BackgroundColor = XLColor.Red;
        ws.Cell("B2").Style = wb.Style;
        using var saved = PackageEditor.Save(wb);
        Assert.AreEqual(new[] { "B2 0" }, ReadCells(saved));
    }

    [TestCase(HiddenTail, "3, 15, 0, 4, 16383, 0")]
    [TestCase("""<col min="5" max="16384" width="0" customWidth="1"/>""", "3, 15, 0, 4, 16383, 0")]
    [TestCase("""<col min="5" max="16384" width="20" hidden="1" customWidth="1"/>""", "3, 15, 0, 4, 16383, 0")]
    [TestCase("""<col min="5" max="5" width="20" hidden="1" customWidth="1"/>""", "3, 15, 0, 4, 6, 28")]
    [TestCase("""<col min="5" max="16384" width="20.710625" customWidth="1"/>""", "3, 15, 0, 4, 4, 95")]
    public void Comment_shape_ignores_hidden_columns_and_stops_at_last_column(string cols, string expected)
    {
        using var file = CreateFile(cols, change: ws =>
        {
            ws.ColumnWidth = 9;
            var comment = ws.Cell("D1").CreateComment();
            comment.AddText("Text");
            comment.Position.SetColumn(4).SetColumnOffset(2).SetRow(1).SetRowOffset(4);
            comment.Style.Size.SetWidth(19.7);
        });
        using var wb = new XLWorkbook(file);
        wb.Worksheet(1).ColumnWidth = 9;
        using var saved = PackageEditor.Save(wb);
        using var document = SpreadsheetDocument.Open(saved, false);
        using var reader = new StreamReader(document.WorkbookPart!.WorksheetParts.Single().VmlDrawingParts.Single().GetStream());
        var anchor = XDocument.Parse(reader.ReadToEnd()).Descendants().Single(e => e.Name.LocalName == "Anchor").Value;
        Assert.AreEqual(expected, string.Join(", ", anchor.Split(", ").Take(6)));

        // The save does not create a column object for each column of the tail.
        Assert.Less(((XLWorksheet)wb.Worksheet(1)).Internals.ColumnsCollection.Count, 20);
    }

    [Test]
    public void Read_of_column_in_tail_without_format_does_not_make_column_used()
    {
        using var file = CreateFile(HiddenTail);
        using var wb = new XLWorkbook(file);
        var ws = wb.Worksheet(1);
        Assert.True(ws.Column(5).IsHidden);
        Assert.True(ws.Column(5).IsEmpty(XLCellsUsedOptions.All));
    }

    [Test]
    public void Columns_before_tail_do_not_get_best_fit_of_tail()
    {
        using var file = CreateFile("""<col min="5" max="16384" width="12" bestFit="1" phonetic="1"/>""");
        using var wb = new XLWorkbook(file);
        wb.Worksheet(1).Style.Fill.BackgroundColor = XLColor.Red;
        using var saved = PackageEditor.Save(wb);
        Assert.AreEqual(
            new[] { "1 ", "5 bestFit phonetic" },
            PackageEditor.Read(saved, Sheet).Descendants().Where(e => e.Name.LocalName == "col")
                .Select(e => (string)e.Attribute("min") + " " + string.Join(' ', e.Attributes().Select(a => a.Name.LocalName).Where(n => n is "bestFit" or "phonetic"))));
    }

    [Test]
    public void Insert_in_tail_keeps_count_of_outline_levels()
    {
        using var file = CreateFile("""<col min="5" max="16384" width="12" outlineLevel="2"/>""");
        using var wb = new XLWorkbook(file);
        var ws = wb.Worksheet(1);
        ws.Column(6).Ungroup(true);
        ws.Column(6).InsertColumnsAfter(1);
        Assert.AreEqual(0, ws.Column(7).OutlineLevel);
        ws.Columns().Ungroup(true);
        using var saved = PackageEditor.Save(wb);
        Assert.Null(ReadOutlineLevel(saved));
    }

    [Test]
    public void Inserted_columns_count_their_outline_level()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Column(2).OutlineLevel = 1;
        ws.Column(2).InsertColumnsAfter(1);
        ws.Column(2).OutlineLevel = 0;
        using var saved = PackageEditor.Save(wb);
        Assert.AreEqual("1", ReadOutlineLevel(saved));
    }

    [TestCase(false)]
    [TestCase(true)]
    public void Insert_beside_formatted_column_gives_format_to_cells_of_rows(bool afterLoad)
    {
        var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A3").Value = 1;
        ws.Row(3).Height = 30;
        ws.Row(5).Height = 30;
        ws.Column(2).Style.Fill.BackgroundColor = XLColor.Red;
        if (afterLoad)
        {
            var file = PackageEditor.Save(wb);
            wb.Dispose();
            wb = new XLWorkbook(file);
            ws = wb.Worksheet(1);
        }

        // The columns B to E are red after the insert.
        ws.Column(2).InsertColumnsAfter(1);
        ws.Column(3).InsertColumnsBefore(2);
        using var saved = PackageEditor.Save(wb);
        wb.Dispose();
        Assert.AreEqual(new[] { "A3 0" }, ReadCells(saved));
        Assert.AreEqual((".RRRR.", ".RRRR.", ".RRRR."), (ReadFills(saved, 3), ReadFills(saved, 4), ReadFills(saved, 5)));
    }

    [Test]
    public void Insert_before_first_column_keeps_format_of_moved_cells()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Row(1).Height = 30;
        ws.Column(1).Style.Fill.BackgroundColor = XLColor.Red;
        ws.Cell("E2").Style.Fill.BackgroundColor = XLColor.Blue;

        // The clear removes the cell A3, so this cell has no format of its own.
        ws.Row(2).CopyTo(ws.Row(3));
        ws.Row(3).Clear();
        ws.Column(1).InsertColumnsBefore(2);
        using var saved = PackageEditor.Save(wb);
        Assert.AreEqual(("..R...", "..R...", "..R..."), (ReadFills(saved, 1), ReadFills(saved, 2), ReadFills(saved, 3)));
    }

    [Test]
    public void Insert_after_formatted_column_keeps_format_of_rows()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Row(1).Style.Fill.BackgroundColor = XLColor.Blue;
        ws.Column(2).Style.Fill.BackgroundColor = XLColor.Red;
        ws.Row(3).Style.Fill.BackgroundColor = XLColor.Blue;
        ws.Column(2).InsertColumnsAfter(2);
        using var saved = PackageEditor.Save(wb);

        // The later format has priority in a cell that is in a formatted row and in a formatted column.
        Assert.AreEqual(("BRRRBB", ".RRR..", "BBBBBB"), (ReadFills(saved, 1), ReadFills(saved, 2), ReadFills(saved, 3)));
    }

    [Test]
    public void Insert_in_tail_gives_format_to_cells_of_rows()
    {
        using var file = CreateFile(
            """<col min="5" max="16384" width="12" style="1"/>""",
            rows: """<row r="1"><c r="A1"><v>1</v></c></row><row r="2" ht="30" customHeight="1"/>""");
        using var wb = new XLWorkbook(file);
        var ws = wb.Worksheet(1);
        ws.Column(5).InsertColumnsAfter(1);
        ws.Column(5).InsertColumnsBefore(1);
        using var saved = PackageEditor.Save(wb);
        Assert.AreEqual(new[] { "A1 0" }, ReadCells(saved));
        Assert.AreEqual((".....R", ".....R"), (ReadFills(saved, 1), ReadFills(saved, 2)));
        Assert.AreEqual("1-5 w=9.140625 s=0|6-16384 w=12 s=1", ReadColumns(saved));
    }

    [Test]
    public void Copy_of_column_gives_format_to_cells_of_rows()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Row(1).Height = 30;
        ws.Column(2).Style.Fill.BackgroundColor = XLColor.Red;
        ws.Column(2).CopyTo(ws.Column(4));

        using var target = new XLWorkbook();
        var targetSheet = target.AddWorksheet();
        targetSheet.Row(1).Height = 30;
        ws.Column(2).CopyTo(targetSheet.Column(3));

        using var saved = PackageEditor.Save(wb);
        using var savedTarget = PackageEditor.Save(target);
        Assert.AreEqual((".R.R..", ".R.R.."), (ReadFills(saved, 1), ReadFills(saved, 2)));
        Assert.AreEqual(("..R...", "..R..."), (ReadFills(savedTarget, 1), ReadFills(savedTarget, 2)));
    }

    [Test]
    public void Copy_of_column_without_format_keeps_format_of_sheet()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Style.Fill.BackgroundColor = XLColor.Red;
        ws.Row(1).Height = 30;
        ws.Column(2).CopyTo(ws.Column(4));
        using var saved = PackageEditor.Save(wb);
        Assert.AreEqual(("RRRRRR", "RRRRRR"), (ReadFills(saved, 1), ReadFills(saved, 2)));
    }

    [Test]
    public void Save_uses_outline_level_of_tail_as_maximum_level()
    {
        using var file = CreateFile("""<col min="2" max="2" width="12" outlineLevel="1"/><col min="5" max="16384" width="12" outlineLevel="3"/>""");
        using var wb = new XLWorkbook(file);
        using var saved = PackageEditor.Save(wb);
        StringAssert.Contains("outlineLevelCol=\"3\"", PackageEditor.ReadElements(saved, Sheet, "sheetFormatPr").Single());
    }

    [Test]
    public void Removed_columns_do_not_count_their_outline_level()
    {
        using var wb = new XLWorkbook();
        var ws = (XLWorksheet)wb.AddWorksheet();
        ws.Column(2).OutlineLevel = 1;
        ws.Column(16384).OutlineLevel = 3;
        ws.Column(4).InsertColumnsAfter(1);
        Assert.AreEqual(1, ws.GetMaxColumnOutline());
        ws.Column(2).Delete();
        Assert.AreEqual(0, ws.GetMaxColumnOutline());

        ws.Column(2).OutlineLevel = 1;
        ws.Columns().Delete();
        using var saved = PackageEditor.Save(wb);
        Assert.Null(ReadOutlineLevel(saved));
    }

    [Test]
    public void Copy_of_sheet_keeps_outline()
    {
        using var file = CreateFile("""<col min="5" max="16384" width="12" hidden="1" outlineLevel="2" collapsed="1"/>""");
        using var wb = new XLWorkbook(file);
        var ws = (XLWorksheet)wb.Worksheet(1);
        Assert.AreEqual(2, ws.Column(6).OutlineLevel);
        ws.Row(3).OutlineLevel = 1;
        ws.Row(3).Collapsed = true;

        var copy = (XLWorksheet)ws.CopyTo("Copy");
        Assert.AreEqual((2, true), (copy.Column(6).OutlineLevel, copy.Column(6).Collapsed));
        Assert.AreEqual((1, true), (copy.Row(3).OutlineLevel, copy.Row(3).Collapsed));
        using var target = new XLWorkbook();
        ws.CopyTo(target, "Copy");
        using var saved = PackageEditor.Save(target);
        Assert.AreEqual("5-16384 w=12 s=0 hidden level=2 collapsed", ReadColumns(saved).Split('|').Last());
    }

    [TestCase(16380, 0)]
    [TestCase(16379, 0)]
    [TestCase(16381, 16380)]
    public void Delete_of_all_columns_of_tail_removes_tail(int firstDeleted, int expectedFirstColumn)
    {
        using var file = CreateFile("""<col min="16380" max="16384" width="0" hidden="1" outlineLevel="1"/>""");
        using var wb = new XLWorkbook(file);
        var ws = (XLWorksheet)wb.Worksheet(1);
        ws.Columns(firstDeleted, 16384).Delete();
        Assert.AreEqual(expectedFirstColumn, ws.Internals.ColumnsCollection.Tail?.FirstColumn ?? 0);
        Assert.AreEqual(expectedFirstColumn > 0, ws.Column(16384).IsHidden);
        Assert.AreEqual(expectedFirstColumn > 0 ? 1 : 0, ws.GetMaxColumnOutline());
    }

    /// <summary>
    /// Read the fills of the columns A to F. R is red, B is blue and a dot is another color.
    /// </summary>
    private static string ReadFills(MemoryStream file, int row)
    {
        file.Position = 0;
        using var wb = new XLWorkbook(file);
        return string.Concat(Enumerable.Range(1, 6).Select(column =>
        {
            var color = wb.Worksheet(1).Cell(row, column).Style.Fill.BackgroundColor;
            return color == XLColor.Red ? 'R' : color == XLColor.Blue ? 'B' : '.';
        }));
    }

    private static string ReadOutlineLevel(MemoryStream file)
    {
        return PackageEditor.Read(file, Sheet).Descendants().Single(e => e.Name.LocalName == "sheetFormatPr").Attribute("outlineLevelCol")?.Value;
    }

    private static string[] ReadCells(MemoryStream file)
    {
        return PackageEditor.Read(file, Sheet).Descendants().Where(e => e.Name.LocalName == "c")
            .Select(e => (string)e.Attribute("r") + " " + ((string)e.Attribute("s") ?? "0")).ToArray();
    }

    /// <summary>
    /// Create a file with the column records. The style 1 has a red fill.
    /// </summary>
    private static MemoryStream CreateFile(string cols, bool withValue = true, string rows = null, Action<IXLWorksheet> change = null)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A2").Style.Fill.BackgroundColor = XLColor.Red;
        if (withValue)
            ws.Cell("A1").Value = 1;

        change?.Invoke(ws);
        var file = PackageEditor.Save(wb);
        rows ??= withValue ? """<row r="1"><c r="A1"><v>1</v></c></row>""" : "";
        XNamespace main = PackageEditor.Main;
        var legacyDrawing = PackageEditor.Read(file, Sheet).Element(main + "legacyDrawing");
        return PackageEditor.Edit(file, Sheet, _ => $"""
            <worksheet xmlns="{PackageEditor.Main}"><cols>{cols}</cols><sheetData>
            {rows}
            </sheetData>{legacyDrawing}</worksheet>
            """);
    }

    private static string ReadColumns(MemoryStream file)
    {
        XNamespace main = PackageEditor.Main;
        return string.Join('|', PackageEditor.Read(file, Sheet).Descendants(main + "col").Select(col =>
            $"{(string)col.Attribute("min")}-{(string)col.Attribute("max")} w={(string)col.Attribute("width")} s={(string)col.Attribute("style")}"
            + ((string)col.Attribute("hidden") == "1" ? " hidden" : "")
            + (col.Attribute("outlineLevel") is { } level ? $" level={level.Value}" : "")
            + ((string)col.Attribute("collapsed") == "1" ? " collapsed" : "")));
    }
}
