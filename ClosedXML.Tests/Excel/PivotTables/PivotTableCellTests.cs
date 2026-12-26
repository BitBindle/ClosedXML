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

    [Test]
    public void Insert_of_rows_moves_the_cells_with_the_pivot_table()
    {
        using var wb = Load();
        var ws = wb.Worksheet("PvOne");

        ws.Row(1).InsertRowsAbove(2);

        Assert.AreEqual("A5", ws.PivotTables.Single().TargetCell.Address.ToString());
        Assert.AreEqual(2074.5, ws.Cell("B6").Value);
        Assert.AreEqual(2074.5, wb.Evaluate("GETPIVOTDATA(\"Amount\",PvOne!A5,\"Region\",\"East\")"));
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

    private static XLWorkbook Load()
    {
        // A save reads the file again, so the stream stays open.
        return new XLWorkbook(TestHelper.GetStreamFromResource(TestHelper.GetResourcePath(RecordedResults)));
    }
}
