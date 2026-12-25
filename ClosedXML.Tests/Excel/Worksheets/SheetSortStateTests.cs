using System;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.Worksheets;

/// <summary>
/// Tests for the sort state that is a child of the <c>worksheet</c> element. The sorted cells are not in an autofilter.
/// </summary>
[TestFixture]
public class SheetSortStateTests
{
    private const string SheetPart = "xl/worksheets/sheet1.xml";
    private const string StylesPart = "xl/styles.xml";
    private const string SortByColor = """<sortState ref="B3:C5"><sortCondition sortBy="cellColor" ref="B3:B5" dxfId="0" /><sortCondition descending="1" ref="C3:C5" /></sortState>""";
    private const string SortByRow = """<sortState columnSort="1" ref="B3:C5"><sortCondition ref="B3:C3" /><sortCondition ref="B5:C5" /></sortState>""";

    [TestCase(SortByColor)]
    [TestCase(SortByRow)]
    [TestCase("""<sortState caseSensitive="1" ref="B3:C5" />""")]
    [Issue("278")]
    public void Sort_state_of_the_file_is_kept(string sortState)
    {
        using var file = CreateFile(sortState);
        using var wb = new XLWorkbook(file);

        AssertSortState(sortState, wb);
        AssertSortState(sortState, wb);
    }

    [TestCase("insert row above", """<sortState ref="B4:C6"><sortCondition sortBy="cellColor" ref="B4:B6" dxfId="0" /><sortCondition descending="1" ref="C4:C6" /></sortState>""")]
    [TestCase("insert first sorted row", """<sortState ref="B4:C6"><sortCondition sortBy="cellColor" ref="B4:B6" dxfId="0" /><sortCondition descending="1" ref="C4:C6" /></sortState>""")]
    [TestCase("insert row inside", """<sortState ref="B3:C6"><sortCondition sortBy="cellColor" ref="B3:B6" dxfId="0" /><sortCondition descending="1" ref="C3:C6" /></sortState>""")]
    [TestCase("insert row below", SortByColor)]
    [TestCase("insert cells above", """<sortState ref="B4:C6"><sortCondition sortBy="cellColor" ref="B4:B6" dxfId="0" /><sortCondition descending="1" ref="C4:C6" /></sortState>""")]
    [TestCase("insert cells above one column", SortByColor)]
    [TestCase("insert cells before one row", SortByColor)]
    [TestCase("insert column before", """<sortState ref="C3:D5"><sortCondition sortBy="cellColor" ref="C3:C5" dxfId="0" /><sortCondition descending="1" ref="D3:D5" /></sortState>""")]
    [TestCase("delete row", """<sortState ref="B3:C4"><sortCondition sortBy="cellColor" ref="B3:B4" dxfId="0" /><sortCondition descending="1" ref="C3:C4" /></sortState>""")]
    [TestCase("delete first sorted column", """<sortState ref="B3:B5"><sortCondition descending="1" ref="B3:B5" /></sortState>""")]
    [TestCase("delete all sorted rows", null)]
    [TestCase("delete all sorted columns", null)]
    [TestCase("delete all sorted cells", null)]
    [Issue("278")]
    public void References_move_with_the_cells(string change, string expected)
    {
        using var file = CreateFile(SortByColor);
        using var wb = new XLWorkbook(file);
        var ws = wb.Worksheet(1);
        switch (change)
        {
            case "insert row above": ws.Row(1).InsertRowsAbove(1); break;
            case "insert first sorted row": ws.Row(3).InsertRowsAbove(1); break;
            case "insert row inside": ws.Row(4).InsertRowsAbove(1); break;
            case "insert row below": ws.Row(5).InsertRowsBelow(1); break;
            case "insert cells above": ws.Range("B1:C1").InsertRowsAbove(1); break;
            case "insert cells above one column": ws.Range("B1:B1").InsertRowsAbove(1); break;
            case "insert cells before one row": ws.Range("A3:A3").InsertColumnsBefore(1); break;
            case "insert column before": ws.Column(1).InsertColumnsBefore(1); break;
            case "delete row": ws.Row(4).Delete(); break;
            case "delete first sorted column": ws.Column(2).Delete(); break;
            case "delete all sorted rows": ws.Rows(3, 5).Delete(); break;
            case "delete all sorted columns": ws.Columns(2, 3).Delete(); break;
            case "delete all sorted cells": ws.Range("B3:C5").Delete(XLShiftDeletedCells.ShiftCellsUp); break;
            default: throw new ArgumentOutOfRangeException(nameof(change));
        }

        AssertSortState(expected, wb);
    }

    [Test]
    [Issue("278")]
    public void Delete_of_the_only_condition_removes_the_sort_state()
    {
        using var file = CreateFile("""<sortState ref="B3:C5"><sortCondition ref="B3:B5" /></sortState>""");
        using var wb = new XLWorkbook(file);

        wb.Worksheet(1).Column(2).Delete();

        AssertSortState(null, wb);
    }

    [TestCase("B3:C5", null)]
    [TestCase("C5:D9", null)]
    [TestCase("E1:F9", SortByColor)]
    [Issue("278")]
    public void Sort_of_the_cells_removes_the_sort_state(string sortedRange, string expected)
    {
        using var file = CreateFile(SortByColor);
        using var wb = new XLWorkbook(file);

        wb.Worksheet(1).Range(sortedRange).Sort();

        AssertSortState(expected, wb);
    }

    [Test]
    [Issue("278")]
    public void Color_stays_after_a_change_of_the_format_ids()
    {
        using var file = CreateFile(SortByColor);
        using var wb = new XLWorkbook(file);
        wb.Worksheet(1).ConditionalFormats.RemoveAll();
        AssertColor(wb, SheetPart);

        // The save writes the formats of the new sheet first.
        wb.AddWorksheet("Other", 1).Range("A1:A2").AddConditionalFormat().WhenIsBlank().Fill.SetBackgroundColor(XLColor.Red);
        AssertColor(wb, SheetPart);
    }

    [Test]
    [Issue("278")]
    public void Copy_of_the_sheet_has_the_sort_state()
    {
        using var file = CreateFile(SortByColor);
        using var wb = new XLWorkbook(file);

        // The other workbook has a different format with the same id.
        using var target = new XLWorkbook();
        target.AddWorksheet("Formats").Range("A1:A2").AddConditionalFormat().WhenIsBlank().Fill.SetBackgroundColor(XLColor.Red);
        wb.Worksheet(1).CopyTo(target, "Copy");
        AssertColor(target, "xl/worksheets/sheet2.xml");

        // A change of the copy does not change the original.
        var copy = wb.Worksheet(1).CopyTo("Copy");
        copy.Row(1).InsertRowsAbove(1);
        AssertSortState(SortByColor, wb);
        AssertSortState(SortByColor.Replace("3:", "4:").Replace("5\"", "6\""), wb, "xl/worksheets/sheet2.xml");
    }

    [Test]
    [Issue("278")]
    public void Sheet_can_have_a_sort_state_and_an_autofilter()
    {
        const string filterSort = """<sortState ref="E2:E4"><sortCondition ref="E2:E4" /></sortState>""";
        using var file = CreateFile(SortByColor, ws => ws.Range("E1:F4").SetAutoFilter(), filterSort);
        using var wb = new XLWorkbook(file);
        AssertSortStates(filterSort, SortByColor);

        // The position of the element in the sheet must be correct also with an element after it.
        wb.Worksheet(1).Range("H1:I1").Merge();
        AssertSortStates(filterSort, SortByColor);

        wb.Worksheet(1).AutoFilter.Sort(1);
        AssertSortStates("""<sortState ref="E2:F4"><sortCondition ref="E1:E4" /></sortState>""", SortByColor);

        wb.Worksheet(1).AutoFilter.Clear();
        AssertSortState(SortByColor, wb);

        void AssertSortStates(params string[] expected)
        {
            using var saved = PackageEditor.Save(wb);
            Assert.AreEqual(expected, PackageEditor.ReadElements(saved, SheetPart, "sortState"));
        }
    }

    [TestCase("""<sortState ref="B3:C5"><sortCondition sortBy="cellColor" ref="B3:B5" dxfId="99" /></sortState>""")]
    [TestCase("""<sortState ref="text" />""")]
    [Issue("278")]
    public void Sort_state_that_is_not_valid_is_not_kept(string sortState)
    {
        using var file = CreateFile(sortState);
        using var wb = new XLWorkbook(file);

        AssertSortState(null, wb);
    }

    /// <summary>
    /// Create a file with a sort state for a sheet. The format 0 has the blue color.
    /// </summary>
    private static MemoryStream CreateFile(string sortState, Action<IXLWorksheet> change = null, string filterSort = null)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("B3").InsertData(new[] { (1, 6), (2, 5), (3, 4) });
        ws.Range("H1:H2").AddConditionalFormat().WhenIsBlank().Fill.SetBackgroundColor(XLColor.Blue);
        change?.Invoke(ws);
        var file = PackageEditor.Save(wb);
        return PackageEditor.Edit(file, SheetPart, xml =>
        {
            var element = SetNamespace(sortState);
            return filterSort is null
                ? xml.Replace("</x:sheetData>", "</x:sheetData>" + element)
                : Regex.Replace(xml, "(<x:autoFilter [^>]*)/>", "$1>" + SetNamespace(filterSort) + "</x:autoFilter>" + element);
        });

        static string SetNamespace(string xml) => xml.Replace("<sortState", $"""<sortState xmlns="{PackageEditor.Main}" """);
    }

    private static void AssertSortState(string expected, XLWorkbook wb, string part = SheetPart)
    {
        using var saved = PackageEditor.Save(wb);
        Assert.AreEqual(expected is null ? [] : new[] { expected }, PackageEditor.ReadElements(saved, part, "sortState"));
    }

    private static void AssertColor(XLWorkbook wb, string part)
    {
        using var saved = PackageEditor.Save(wb);
        XNamespace main = PackageEditor.Main;
        var formatId = (int)PackageEditor.Read(saved, part).Descendants(main + "sortCondition").First().Attribute("dxfId");
        StringAssert.Contains(XLColor.Blue.Color.ToArgb().ToString("X"), PackageEditor.ReadElements(saved, StylesPart, "dxf")[formatId]);
    }
}
