using System;
using System.IO;
using System.Linq;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.PivotTables;

/// <summary>
/// Excel writes the values of a pivot table to the cells of the sheet. ClosedXML does not calculate them, so it must keep them.
/// </summary>
[TestFixture]
[Issue("397")]
public class PivotTableCellTests
{
    private const string RecordedResults = @"Other\PivotTable\GetPivotData\RecordedResults.xlsx";

    [Test]
    public void Load_and_save_keep_the_values_and_the_formats()
    {
        using var wb = Load();
        AssertCells(wb.Worksheet("PvDates"));

        using var saved = SaveAndLoad(wb);
        AssertCells(saved.Worksheet("PvDates"));

        static void AssertCells(IXLWorksheet ws)
        {
            Assert.AreEqual("Row Labels", ws.Cell("A3").Value);
            Assert.AreEqual(new DateTime(2024, 1, 15), ws.Cell("A4").Value);
            Assert.AreEqual(100, ws.Cell("B4").Value);
            Assert.AreNotEqual(ws.Style.NumberFormat, ws.Cell("A4").Style.NumberFormat);
        }
    }

    [Test]
    public void Load_and_save_keep_the_merged_cells()
    {
        using var wb = LoadWithMergedCells();
        CollectionAssert.AreEqual(new[] { "A4:A5" }, GetMergedCells(wb.Worksheet("PvOne")));

        using var saved = SaveAndLoad(wb);
        CollectionAssert.AreEqual(new[] { "A4:A5" }, GetMergedCells(saved.Worksheet("PvOne")));
    }

    [Test]
    public void Load_and_save_keep_the_cells_of_a_file_of_excel()
    {
        using var stream = TestHelper.GetStreamFromResource(TestHelper.GetResourcePath(@"Other\PivotTableReferenceFiles\ClearPivotTableRenderedRangeWhenLoading\inputfile.xlsx"));
        using var wb = new XLWorkbook(stream);
        AssertCells(wb.Worksheet("Sheet1"));

        using var saved = SaveAndLoad(wb);
        AssertCells(saved.Worksheet("Sheet1"));

        static void AssertCells(IXLWorksheet ws)
        {
            Assert.IsFalse(ws.Cell("B1").IsEmpty());
            Assert.AreEqual(1086, ws.Cell("B2").Value);
            Assert.AreEqual(387.48, ws.Cell("C2").GetDouble(), 1e-9);
            Assert.IsFalse(ws.Cell("D5").IsEmpty());
        }
    }

    [Test]
    public void Formula_can_read_a_cell_of_the_pivot_table()
    {
        using var wb = Load();
        Assert.AreEqual(2 * 2074.5, wb.Evaluate("PvOne!B4*2"));
    }

    [Test]
    public void Delete_of_the_pivot_table_clears_its_cells()
    {
        using var wb = Load();
        var ws = wb.Worksheet("PvPair");
        ws.Cell("C4").Value = "x";

        ws.PivotTables.Delete("pvt_pair_right");

        Assert.IsTrue(ws.Range("D3:E7").IsEmpty());
        Assert.AreEqual("x", ws.Cell("C4").Value);
        Assert.AreEqual(2074.5, ws.Cell("B4").Value);
    }

    [Test]
    public void Move_of_the_pivot_table_clears_the_old_cells()
    {
        using var wb = Load();
        var ws = wb.Worksheet("PvOne");
        ws.Cell("D3").Value = "x";
        var pivotTable = ws.PivotTables.Single();
        pivotTable.TargetCell = pivotTable.TargetCell;
        Assert.AreEqual(2074.5, ws.Cell("B4").Value);

        pivotTable.TargetCell = ws.Cell("D3");
        Assert.IsTrue(ws.Range("A3:B9").IsEmpty());

        // The cells of the new area have no values of the pivot table, so a second move keeps them.
        pivotTable.TargetCell = ws.Cell("H3");
        Assert.AreEqual("x", ws.Cell("D3").Value);
    }

    [Test]
    public void Report_filter_that_moves_the_pivot_table_clears_the_old_cells()
    {
        using var wb = Load();
        var ws = wb.Worksheet("PvOne");

        ws.PivotTables.Single().ReportFilters.Add("Product");

        Assert.IsTrue(ws.Range("A3:B9").IsEmpty());
    }

    [TestCase("PvOne", "A3:B9")]
    [TestCase("PvFilter", "A1:B8")]
    public void Refresh_of_the_cache_keeps_the_cells(string sheetName, string address)
    {
        using var wb = Load();
        var ws = wb.Worksheet(sheetName);
        var pivotTable = ws.PivotTables.Single();
        var corner = pivotTable.TargetCell.Address;
        var values = ws.Range(address).Cells().Select(cell => cell.Value).ToList();

        pivotTable.PivotCache.Refresh();

        Assert.AreEqual(corner, pivotTable.TargetCell.Address);
        CollectionAssert.AreEqual(values, ws.Range(address).Cells().Select(cell => cell.Value));

        // A delete of the pivot table still finds the cells.
        ws.PivotTables.Delete(pivotTable.Name);
        Assert.IsTrue(ws.Range("A3:B8").IsEmpty());
    }

    [Test]
    public void Refresh_that_removes_a_report_filter_clears_the_old_cells()
    {
        using var wb = Load();
        var ws = wb.Worksheet("PvFilter");
        wb.Worksheet("Source").Cell("B1").Value = "Other";

        var pivotTable = ws.PivotTables.Single();
        pivotTable.PivotCache.Refresh();

        Assert.AreNotEqual("A3", pivotTable.TargetCell.Address.ToString());
        Assert.IsTrue(ws.Range("A3:B8").IsEmpty());
    }

    [Test]
    public void Delete_of_rows_in_the_pivot_table_keeps_the_cells_of_the_user_below_it()
    {
        using var wb = Load();
        var ws = wb.Worksheet("PvOne");
        ws.Cell("A11").Value = "x";
        ws.Rows(5, 7).Delete();
        Assert.AreEqual("x", ws.Cell("A8").Value);

        // The rows of the values are different from the rows of the labels now.
        Assert.AreEqual(XLError.CellReference, wb.Evaluate("GETPIVOTDATA(\"Amount\",PvOne!A3,\"Region\",\"East\")"));

        ws.PivotTables.Delete("pivot-PvOne");

        Assert.IsTrue(ws.Range("A3:B7").IsEmpty());
        Assert.AreEqual("x", ws.Cell("A8").Value);
    }

    [TestCase(1)]
    [TestCase(3)]
    public void Insert_of_rows_moves_the_cells_with_the_pivot_table(int row)
    {
        using var wb = Load();
        var ws = wb.Worksheet("PvOne");

        ws.Row(row).InsertRowsAbove(2);

        Assert.AreEqual("A5", ws.PivotTables.Single().TargetCell.Address.ToString());
        Assert.AreEqual(2074.5, ws.Cell("B6").Value);
        Assert.AreEqual(2074.5, wb.Evaluate("GETPIVOTDATA(\"Amount\",PvOne!A5,\"Region\",\"East\")"));
    }

    [TestCase("A10:A10", true, true)]
    [TestCase("A10:B10", true, false)]
    [TestCase("B10:C11", true, false)]
    [TestCase("C3:C3", false, true)]
    [TestCase("C2:C10", false, false)]
    [TestCase("C5:D6", false, false)]
    public void Insert_at_the_edge_of_the_pivot_table_does_not_change_it(string insertedCells, bool isBelow, bool isFullInsert)
    {
        using var wb = Load();
        var ws = wb.Worksheet("PvOne");
        var range = ws.Range(insertedCells);
        if (isBelow && isFullInsert)
            ws.Row(10).InsertRowsAbove(1);
        else if (isBelow)
            range.InsertRowsAbove(range.RowCount());
        else if (isFullInsert)
            ws.Column(3).InsertColumnsBefore(1);
        else
            range.InsertColumnsBefore(range.ColumnCount());

        // The new cells have the values of the user.
        ws.Range(insertedCells).Value = "x";
        Assert.AreEqual(2074.5, wb.Evaluate("GETPIVOTDATA(\"Amount\",PvOne!A3,\"Region\",\"East\")"));
        var copy = ws.CopyTo("Copy");
        ws.PivotTables.Delete("pivot-PvOne");

        foreach (var sheet in new[] { ws, copy })
        {
            Assert.IsTrue(sheet.Range("A3:B9").IsEmpty());
            Assert.IsTrue(sheet.Range(insertedCells).Cells().All(cell => cell.Value.Equals("x")));
        }
    }

    [Test]
    public void Insert_in_the_pivot_table_keeps_the_new_values_of_the_user()
    {
        using var wb = Load();
        var ws = wb.Worksheet("PvOne");
        ws.Row(5).InsertRowsAbove(1);
        ws.Cell("A5").Value = "x";

        ws.PivotTables.Delete("pivot-PvOne");

        Assert.IsTrue(ws.Range("A3:B4").IsEmpty());
        Assert.AreEqual("x", ws.Cell("A5").Value);
        Assert.IsTrue(ws.Range("A6:B10").IsEmpty());
    }

    [Test]
    public void Copy_of_the_sheet_has_no_cells_of_the_pivot_table()
    {
        using var wb = Load();
        var ws = wb.Worksheet("PvOne");
        ws.Cell("D3").Value = "x";

        var copy = ws.CopyTo("Copy");

        Assert.IsTrue(copy.Range("A3:B9").IsEmpty());
        Assert.AreEqual("x", copy.Cell("D3").Value);
        Assert.AreEqual(2074.5, ws.Cell("B4").Value);
    }

    [Test]
    public void Copy_of_the_sheet_has_no_merged_cells_and_rules_of_the_pivot_table()
    {
        using var wb = LoadWithMergedCells();
        var ws = wb.Worksheet("PvOne");
        ws.Range("D1:E1").Merge();
        ws.Range("B4:B8").AddConditionalFormat().WhenGreaterThan(1).Font.SetBold();
        ws.SparklineGroups.Add("B5", "Source!D2:D5");

        var copy = ws.CopyTo("Copy");

        CollectionAssert.AreEqual(new[] { "D1:E1" }, GetMergedCells(copy));
        Assert.IsEmpty(copy.ConditionalFormats);
        Assert.IsEmpty(copy.SparklineGroups.SelectMany(group => group));
        CollectionAssert.AreEquivalent(new[] { "A4:A5", "D1:E1" }, GetMergedCells(ws));
    }

    [Test]
    public void Delete_of_a_new_pivot_table_keeps_the_cells_of_the_user()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = "Name";
        ws.Cell("A2").Value = "Pie";
        ws.Cell("C1").Value = "x";
        ws.PivotTables.Add("pt", ws.Cell("C1"), ws.Range("A1:A2"));

        ws.PivotTables.Delete("pt");

        Assert.AreEqual("x", ws.Cell("C1").Value);
    }

    private static XLWorkbook SaveAndLoad(XLWorkbook wb)
    {
        using var ms = new MemoryStream();
        wb.SaveAs(ms);
        return new XLWorkbook(ms);
    }

    private static string[] GetMergedCells(IXLWorksheet ws)
    {
        return ws.MergedRanges.Select(range => range.RangeAddress.ToString()!).ToArray();
    }

    private static XLWorkbook LoadWithMergedCells()
    {
        using var resource = TestHelper.GetStreamFromResource(TestHelper.GetResourcePath(RecordedResults));
        var file = new MemoryStream();
        resource.CopyTo(file);
        PackageEditor.Edit(file, "xl/worksheets/sheet2.xml", xml => xml.Replace("</sheetData>", "</sheetData><mergeCells count=\"1\"><mergeCell ref=\"A4:A5\"/></mergeCells>"));
        return new XLWorkbook(file);
    }

    private static XLWorkbook Load()
    {
        // A save reads the file again, so the stream stays open.
        return new XLWorkbook(TestHelper.GetStreamFromResource(TestHelper.GetResourcePath(RecordedResults)));
    }
}
