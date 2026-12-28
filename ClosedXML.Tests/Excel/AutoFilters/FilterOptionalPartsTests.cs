using System;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.AutoFilters;

/// <summary>
/// Tests for the optional parts of an autofilter of a file. ClosedXML does not use them.
/// </summary>
[TestFixture]
public class FilterOptionalPartsTests
{
    private const string SheetPart = "xl/worksheets/sheet1.xml";
    private const string TablePart = "xl/tables/table1.xml";
    private const string Extensions = """<extLst><ext uri="x" /></extLst>""";
    private const string Calendar = """<filterColumn colId="0"><filters calendarType="gregorian"><filter val="1" /></filters></filterColumn>""";
    private const string ColumnExtensions = """<filterColumn colId="0"><extLst><ext uri="x" /></extLst></filterColumn>""";
    private const string TopItems = """<filterColumn colId="0"><top10 val="2" filterVal="5" /></filterColumn>""";
    private const string TopPercent = """<filterColumn colId="0"><top10 percent="1" val="40" filterVal="5" /></filterColumn>""";
    private const string Average = """<filterColumn colId="0"><dynamicFilter type="aboveAverage" val="2" maxVal="5" /></filterColumn>""";

    [Test]
    [Issue("280")]
    public void Optional_part_is_kept(
        [Values(
            Calendar,
            ColumnExtensions,
            TopItems,
            TopPercent,
            Average,
            Extensions,
            """<filterColumn colId="1" hiddenButton="1"><extLst><ext uri="x" /></extLst></filterColumn>""",
            Calendar + """<sortState ref="A2:B5"><sortCondition ref="A2:A5" /></sortState>""" + Extensions)] string content,
        [Values] bool isInTable)
    {
        using var file = CreateFile(content, isInTable);
        using var wb = new XLWorkbook(file);

        AssertFilter(content, wb, isInTable);
        AssertFilter(content, wb, isInTable);

        using var target = new XLWorkbook();
        wb.Worksheet(1).CopyTo(target, "Copy");
        AssertFilter(content, target, isInTable);
    }

    [TestCase("""<top10 val="2" filterVal="5" />""")]
    [TestCase("""<dynamicFilter type="aboveAverage" val="2.5" maxVal="5" />""")]
    [Issue("280")]
    public void Delete_of_a_different_column_with_a_condition_keeps_the_optional_value(string filter)
    {
        using var file = CreateFile($"""<filterColumn colId="0"><filters><filter val="1" /></filters></filterColumn><filterColumn colId="1">{filter}</filterColumn>""", isInTable: false);
        using var wb = new XLWorkbook(file);

        wb.Worksheet(1).Column(1).Delete();

        AssertFilter($"""<filterColumn colId="0">{filter}</filterColumn>""", wb, isInTable: false);
    }

    [Test]
    [Issue("280")]
    public void Delete_of_a_different_column_does_not_write_a_new_average()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new[] { new object[] { "x", "Number" }, new object[] { "a", 1 }, new object[] { "a", 2 }, new object[] { "b", 9 } });
        var filter = ws.Range("A1:B4").SetAutoFilter();
        filter.Column(1).AddFilter("a");
        filter.Column(2).AboveAverage();
        ws.Cell("B2").Value = 3;

        ws.Column(1).Delete();

        AssertFilter("""<filterColumn colId="0"><dynamicFilter type="aboveAverage" /></filterColumn>""", wb, isInTable: false);
        Assert.AreEqual(4, ws.AutoFilter.Column(1).DynamicValue);
        Assert.IsFalse(ws.Row(4).IsHidden);
    }

    [TestCase(TopItems)]
    [TestCase(Average)]
    [Issue("280")]
    public void Optional_value_stays_with_a_moved_column(string content)
    {
        using var file = CreateFile(content, isInTable: false);
        using var wb = new XLWorkbook(file);
        var ws = wb.Worksheet(1);

        ws.Column(1).InsertColumnsBefore(1);
        ws.Row(1).InsertRowsAbove(1);

        AssertFilter(content, wb, isInTable: false);
    }

    [Test]
    [Issue("280")]
    public void Value_of_the_old_cells_is_not_kept(
        [Values("cell", "formula", "row", "reapply")] string change,
        [Values] bool isInTable)
    {
        foreach (var (content, expected) in new[]
                 {
                     (TopItems, """<filterColumn colId="0"><top10 val="2" /></filterColumn>"""),
                     (Average, """<filterColumn colId="0"><dynamicFilter type="aboveAverage" /></filterColumn>""")
                 })
        {
            using var file = CreateFile(content, isInTable, hasFormula: true);
            using var wb = new XLWorkbook(file);
            var ws = wb.Worksheet(1);
            var filter = GetFilter(wb, isInTable);
            AssertFilter(content, wb, isInTable);
            var expectedAfterChange = expected;
            switch (change)
            {
                case "cell":
                    ws.Cell("A2").Value = 9;
                    break;

                // The formula of the cell A4 uses this cell. The save does not calculate the formula.
                case "formula":
                    ws.Cell("D1").Value = 9;
                    break;

                case "row":
                    ws.Row(5).Delete();
                    break;

                case "reapply":
                    filter.Reapply();
                    expectedAfterChange = expected.Replace("aboveAverage\"", "aboveAverage\" val=\"2.5\"");
                    break;
            }

            AssertFilter(expectedAfterChange, wb, isInTable);
        }
    }

    [Test]
    [Issue("280")]
    public void Average_is_written_after_a_reapply_and_not_after_the_next_change_of_the_cells([Values] bool reapply)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new object[] { "Header", 1, 2, 3, 4 });
        ws.Range("A1:A5").SetAutoFilter().Column(1).AboveAverage(reapply);
        AssertFilter("""<filterColumn colId="0"><dynamicFilter type="aboveAverage" val="2.5" /></filterColumn>""", wb, isInTable: false);

        ws.Cell("A5").Value = 8;
        AssertFilter("""<filterColumn colId="0"><dynamicFilter type="aboveAverage" /></filterColumn>""", wb, isInTable: false);

        ws.AutoFilter.Reapply();
        AssertFilter("""<filterColumn colId="0"><dynamicFilter type="aboveAverage" val="3.5" /></filterColumn>""", wb, isInTable: false);
    }

    [TestCase(Calendar, "add value", """<filterColumn colId="0"><filters calendarType="gregorian"><filter val="1" /><filter val="2" /></filters></filterColumn>""")]
    [TestCase(Calendar, "clear and add value", """<filterColumn colId="0"><filters><filter val="2" /></filters></filterColumn>""")]
    [TestCase(Calendar + Extensions, "add value", """<filterColumn colId="0"><filters calendarType="gregorian"><filter val="1" /><filter val="2" /></filters></filterColumn>""")]
    [TestCase(ColumnExtensions + Extensions, "add value", """<filterColumn colId="0"><filters><filter val="2" /></filters></filterColumn>""")]
    [TestCase(ColumnExtensions + Extensions, "clear", "")]
    [TestCase(TopItems + Extensions, "top", """<filterColumn colId="0"><top10 val="2" /></filterColumn>""")]
    [TestCase(Extensions, "disable and enable", "")]
    [Issue("280")]
    public void New_filter_of_the_user_removes_the_old_parts(string content, string change, string expected)
    {
        foreach (var isInTable in new[] { false, true })
        {
            using var file = CreateFile(content, isInTable);
            using var wb = new XLWorkbook(file);
            var filter = GetFilter(wb, isInTable);
            switch (change)
            {
                case "add value":
                    filter.Column(1).AddFilter(2, false);
                    break;
                case "clear and add value":
                    filter.Column(1).Clear(false);
                    filter.Column(1).AddFilter(2, false);
                    break;
                case "clear":
                    filter.Column(1).Clear(false);
                    break;
                case "top":
                    filter.Column(1).Top(2, reapply: false);
                    break;
                case "disable and enable":
                    filter.Clear();
                    ((XLAutoFilter)filter).IsEnabled = true;
                    break;
            }

            AssertFilter(expected, wb, isInTable);
        }
    }

    [Test]
    [Issue("280")]
    public void Calendar_that_is_not_known_is_not_kept()
    {
        using var file = CreateFile(Calendar.Replace("gregorian", "unknown"), isInTable: false);
        using var wb = new XLWorkbook(file);

        AssertFilter(Calendar.Replace(" calendarType=\"gregorian\"", ""), wb, isInTable: false);
    }

    [Test]
    [Issue("280")]
    public void Extension_list_after_a_condition_is_not_kept()
    {
        // The schema does not permit a condition and an extension list in the same column.
        const string column = """<filterColumn colId="0"><filters><filter val="1" /></filters></filterColumn>""";
        using var file = CreateFile(column.Replace("</filterColumn>", Extensions + "</filterColumn>"), isInTable: false);
        using var wb = new XLWorkbook(file);

        AssertFilter(column, wb, isInTable: false);
    }

    private static IXLAutoFilter GetFilter(XLWorkbook wb, bool isInTable)
    {
        return isInTable ? wb.Worksheet(1).Table("T").AutoFilter : wb.Worksheet(1).AutoFilter;
    }

    private static MemoryStream CreateFile(string content, bool isInTable, bool hasFormula = false)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new object[] { new[] { "First", "Second" }, new[] { 1, 6 }, new[] { 2, 5 }, new[] { 3, 4 }, new[] { 4, 3 } });
        ws.Cell("D1").Value = 3;
        if (hasFormula)
            ws.Cell("A4").FormulaA1 = "D1";

        if (isInTable)
            ws.Range("A1:B5").CreateTable("T");
        else
            ws.Range("A1:B5").SetAutoFilter();

        var file = new MemoryStream();
        wb.SaveAs(file, new SaveOptions { EvaluateFormulasBeforeSaving = true });
        return PackageEditor.Edit(file, isInTable ? TablePart : SheetPart, xml =>
        {
            var changed = Regex.Replace(xml, "<x:autoFilter ([^>]*)/>", $"""<x:autoFilter $1 xmlns="{PackageEditor.Main}">{content}</x:autoFilter>""");
            Assert.AreNotEqual(xml, changed);
            return changed;
        });
    }

    private static void AssertFilter(string expected, XLWorkbook wb, bool isInTable)
    {
        using var saved = PackageEditor.Save(wb);
        var filter = PackageEditor.ReadElements(saved, isInTable ? TablePart : SheetPart, "autoFilter").Single();
        Assert.AreEqual(expected, Regex.Replace(filter, "^<autoFilter [^>]*>|</autoFilter>$", ""));
    }
}
