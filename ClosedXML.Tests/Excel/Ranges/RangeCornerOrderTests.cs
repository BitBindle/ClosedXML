using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using ClosedXML.Excel;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.Ranges;

/// <summary>
/// Tests of ranges and references whose first corner is not the top left cell, for example <c>B1:A3</c>.
/// </summary>
[TestFixture]
internal class RangeCornerOrderTests
{
    private static readonly string[] Addresses = ["B1:A3", "A3:B1", "B3:A1"];

    private static readonly Dictionary<string, Func<IXLRange, object>> Members = new()
    {
        { "RangeAddress", r => r.RangeAddress.ToString() },
        { "RowCount", r => r.RowCount() },
        { "ColumnCount", r => r.ColumnCount() },
        { "Cell", r => r.Cell(2, 2).Address.ToString() },
        { "FirstCell", r => r.FirstCell().Address.ToString() },
        { "LastCell", r => r.LastCell().Address.ToString() },
        { "FirstCellUsed", r => r.FirstCellUsed().Address.ToString() },
        { "LastCellUsed", r => r.LastCellUsed().Address.ToString() },
        { "RangeUsed", r => r.RangeUsed().RangeAddress.ToString() },
        { "Rows", r => GetAddresses(r.Rows()) },
        { "Columns", r => GetAddresses(r.Columns()) },
        { "LastRow", r => r.LastRow().RangeAddress.ToString() },
        { "LastColumn", r => r.LastColumn().RangeAddress.ToString() },
        { "Range", r => r.Range("B3:A2").RangeAddress.ToString() },
        { "Contains", r => r.Contains("A2:B2") },
        { "Intersects", r => r.Intersects("B2:C5") },
        { "Grow", r => r.Grow().RangeAddress.ToString() },
        { "Shrink", r => r.Grow(2).Shrink().RangeAddress.ToString() },
        { "SurroundingCells", r => string.Join(",", r.SurroundingCells().Select(cell => cell.Address.ToString()).Order()) },
        { "InsertRowsAbove", r => GetAddresses(r.InsertRowsAbove(1)) },
        { "InsertRowsBelow", r => GetAddresses(r.InsertRowsBelow(1)) },
        { "InsertColumnsBefore", r => GetAddresses(r.InsertColumnsBefore(1)) },
        { "InsertColumnsAfter", r => GetAddresses(r.InsertColumnsAfter(1)) },
        { "CopyTo", r => r.CopyTo(r.Worksheet.Range("F7:E5")).RangeAddress.ToString() },
        { "Transpose", r => Change(r, () => r.Transpose(XLTransposeOptions.MoveCells)) },
        { "SortLeftToRight", r => Change(r, () => r.SortLeftToRight(XLSortOrder.Descending)) },
        { "Merge", r => Change(r, () => r.Merge()) },
        { "Unmerge", r => Change(r, () => { r.Worksheet.Range("A1:B3").Merge(); r.Unmerge(); }) },
        { "CreateTable", r => r.CreateTable("Data").Fields.Count() },
        { "SetAutoFilter", r => r.SetAutoFilter().Range.RangeAddress.ToString() },
        { "AddToNamed", r => Change(r, () => r.AddToNamed("Name")) },
        { "Row insert", r => Change(r, () => r.Worksheet.Row(2).InsertRowsAbove(1)) },
        { "Column insert", r => Change(r, () => r.Worksheet.Column(2).InsertColumnsBefore(1)) },
    };

    private static IEnumerable<string> MemberNames => Members.Keys;

    [Test]
    [Issue("247")]
    public void Member_has_the_result_of_the_normal_address([ValueSource(nameof(MemberNames))] string member, [ValueSource(nameof(Addresses))] string address)
    {
        Assert.AreEqual(GetResult("A1:B3"), GetResult(address));

        string GetResult(string rangeAddress)
        {
            using var wb = new XLWorkbook();
            var ws = CreateSheet(wb, "Sheet");
            var range = ws.Range(rangeAddress);
            var result = Members[member](range);
            var cells = ws.Cells("A1:H9").Select(cell => $"{cell.Address}={cell.Value}");
            var mergedRanges = ws.MergedRanges.Select(merged => merged.RangeAddress.ToString());
            var names = wb.DefinedNames.Select(name => name.RefersTo);
            return string.Join("\n", new[] { $"{result} {range.RangeAddress}" }.Concat(cells).Concat(mergedRanges).Concat(names));
        }
    }

    [Test]
    [Issue("247")]
    public void Merge_keeps_the_value_of_the_top_left_cell([ValueSource(nameof(Addresses))] string address)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = "text";

        ws.Range(address).Merge();

        Assert.AreEqual("text", ws.Cell("A1").Value);
        Assert.AreEqual("A1:B3", ws.Cell("A2").MergedRange().RangeAddress.ToString());
    }

    [Test]
    [Issue("247")]
    public void Members_that_take_an_address_use_the_normal_area([ValueSource(nameof(Addresses))] string address)
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb, "Sheet");

        ws.PageSetup.PrintAreas.Add(address);
        Assert.AreEqual("A1:B3", ws.PageSetup.PrintAreas.Single().RangeAddress.ToString());

        ws.Range(address).CreateDataValidation().WholeNumber.EqualTo(1);
        Assert.AreEqual("A1:B3", ws.DataValidations.Single().Ranges.Single().RangeAddress.ToString());

        ws.Range(address).AddConditionalFormat().WhenIsBlank().Font.SetBold();
        Assert.AreEqual("A1:B3", ws.ConditionalFormats.Single().Range.RangeAddress.ToString());

        ws.SparklineGroups.Add("F3:F1", address);
        Assert.AreEqual("F1=A1:B1,F2=A2:B2,F3=A3:B3", string.Join(",", ws.SparklineGroups.Single()
            .OrderBy(sparkline => sparkline.Location.Address.RowNumber)
            .Select(sparkline => $"{sparkline.Location.Address}={sparkline.SourceData.RangeAddress}")));

        var table = ws.Range("A1:B2").CreateTable("Data");
        table.Resize(address);
        Assert.AreEqual("A1:B3", table.RangeAddress.ToString());
        Assert.AreEqual(2, table.Fields.Count());

        wb.AddWorksheet("Pivot").PivotTables.Add("Pivot", wb.Worksheet("Pivot").Cell("A1"), CreateSheet(wb, "Source").Range(address));
        using var stream = new MemoryStream();
        Assert.DoesNotThrow(() => wb.SaveAs(stream, true));
    }

    [Test]
    [Issue("247")]
    public void All_ways_to_get_a_range_give_the_same_object()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet");
        var other = wb.AddWorksheet("Other");
        var expected = ws.Range("A1:B3");
        var parent = ws.Range("D9:A1");
        var foreignAddress = other.Range("B3:A1").RangeAddress;

        IXLRange[] ranges =
        [
            ws.Range("B1:A3"),
            ws.Range("B1", "A3"),
            ws.Range(3, 1, 1, 2),
            ws.Range(ws.Cell("B3"), ws.Cell("A1")),
            ws.Range(ws.Cell("A3").Address, ws.Cell("B1").Address),
            ws.Ranges("D1,B1:A3").Single(range => range.RowCount() == 3),
            wb.Range("Sheet!B1:A3"),
            wb.Ranges("Sheet!B1:A3").Single(),
            parent.Range("B1:A3"),
            parent.Range("B1", "A3"),
            parent.Range(3, 2, 1, 1),
            parent.Range(ws.Cell("B3"), ws.Cell("A1")),
            parent.Ranges("B1:A3").Single()
        ];

        foreach (var range in ranges)
            Assert.AreSame(expected, range);

        // The absolute marks are a part of the address, so a range with these marks is a different object.
        Assert.AreSame(ws.Range("$A$1:$B$3"), ws.Range("$B$3:$A$1"));

        Assert.AreEqual("A1:B3", foreignAddress.ToString());
        Assert.AreEqual("A1:C1048576", ws.Range("C:A").RangeAddress.FirstAddress + ":" + ws.Range("C:A").RangeAddress.LastAddress);
        Assert.AreEqual("A1:XFD3", ws.Range("3:1").RangeAddress.FirstAddress + ":" + ws.Range("3:1").RangeAddress.LastAddress);
        Assert.AreEqual("B2:B4", ws.Range("B2:C9").Column(1).Column(3, 1).RangeAddress.ToString());
        Assert.AreEqual("B2:D2", ws.Range("B2:E9").Row(1).Row(3, 1).RangeAddress.ToString());
    }

    [TestCase("$B1:A$3", "A1:$B$3")]
    [TestCase("A$3:$B1", "A1:$B$3")]
    [TestCase("$B$3:A1", "A1:$B$3")]
    [TestCase("B3:$A$1", "$A$1:B3")]
    [TestCase("$A3:B$1", "$A$1:B3")]
    [Issue("247")]
    public void Absolute_marks_stay_with_their_row_and_column(string address, string expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet");
        Assert.AreEqual(expected, ws.Range(address).RangeAddress.ToString());

        // The name keeps the text of the user.
        wb.DefinedNames.Add("Name", "Sheet!" + address);
        Assert.AreEqual("Sheet!" + address, wb.DefinedName("Name").RefersTo);
        Assert.AreEqual(expected, wb.DefinedName("Name").Ranges.Single().RangeAddress.ToString());
    }

    [Test]
    [Issue("247")]
    public void Range_must_be_inside_its_parent_range()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var parent = ws.Range("B2:C4");

        Assert.Throws<ArgumentOutOfRangeException>(() => parent.Range(ws.Cell("C4"), ws.Cell("A1")));
        Assert.Throws<ArgumentOutOfRangeException>(() => parent.Range(ws.Cell("A3"), ws.Cell("C2")));

        // An invalid corner has no position, so the corners keep their order.
        var invalidAddress = ws.Range(2, 2, 0, 0).RangeAddress;
        Assert.IsFalse(invalidAddress.IsValid);
        Assert.AreEqual("B2", invalidAddress.FirstAddress.ToString());

        // The rows below a header row without data rows are an empty area. It must not become the header row.
        var header = ws.Range("E1:F1");
        Assert.Throws<ArgumentOutOfRangeException>(() => header.Range(header.FirstCell().CellBelow(), header.LastCell()));
    }

    [Test]
    [Issue("247")]
    public void Autofilter_of_a_table_with_only_a_totals_row_does_not_have_the_row_above()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var table = ws.Cell("B3").InsertTable(new[] { new { a = 1, b = 2 }, new { a = 3, b = 4 } });
        table.ShowTotalsRow = true;
        table.ShowHeaderRow = false;

        table.DataRange!.Delete(XLShiftDeletedCells.ShiftCellsUp);

        Assert.AreEqual("B4:C4", table.RangeAddress.ToString());
        Assert.AreEqual("B4:C4", table.AutoFilter.Range!.RangeAddress.ToString());
    }

    [TestCase("SUM(B1:A3)", 66, 163)]
    [TestCase("SUM(A3:B1)", 66, 163)]
    [TestCase("SUM(B3:A1)", 66, 163)]
    [TestCase("SUM($B1:A$3)", 66, 163)]
    [TestCase("SUM(Sheet!B1:A3)", 66, 163)]
    [TestCase("SUM(Sheet:Other!B1:A3)", 132, 229)]
    [TestCase("SUM(B:A)", 66, 163)]
    [TestCase("SUM(3:1)", 66, 163)]
    [TestCase("SUM(Name)", 66, 163)]
    [TestCase("SUM(INDIRECT(\"B1:A3\"))", 66, 163)]
    [TestCase("ROWS(B3:A1)+COLUMNS(B3:A1)", 5, 5)]
    [Issue("247")]
    public void Formula_calculates_the_normal_area(string formula, double expected, double expectedAfterChange)
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb, "Sheet");
        CreateSheet(wb, "Other");
        wb.DefinedNames.Add("Name", "Sheet!$B$1:$A$3");
        ws.Cell("H9").FormulaA1 = formula;

        Assert.AreEqual(expected, ws.Cell("H9").Value);

        // A3 is not a corner of each reference, so this checks the area in the dependency tree.
        ws.Cell("A3").Value = 100;

        Assert.AreEqual(expectedAfterChange, ws.Cell("H9").Value);
        Assert.AreEqual(formula, ws.Cell("H9").FormulaA1);
    }

    [Test]
    [Issue("247")]
    public void Structured_reference_can_have_the_columns_in_any_order()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertTable(new[] { new { a = 1, b = 10, c = 100 }, new { a = 2, b = 20, c = 200 } }, "Data");
        ws.Cell("H9").FormulaA1 = "SUM(Data[[b]:[a]])";

        Assert.AreEqual(33, ws.Cell("H9").Value);
    }

    [TestCase("$B1:A$3", "$B2:A$4", "$C1:B$3", "$B1:A$2")]
    [TestCase("$A3:B$1", "$A4:B$2", "$B3:C$1", "$A2:B$1")]
    [TestCase("B3:$A$1", "B4:$A$2", "C3:$B$1", "B2:$A$1")]
    [TestCase("$3:1", "$4:2", "$3:1", "$2:1")]
    [TestCase("$B:A", "$B:A", "$C:B", "$B:A")]
    [Issue("247")]
    public void Shift_of_a_reference_keeps_the_order_and_the_absolute_marks(string reference, string rowInsert, string columnInsert, string rowDelete)
    {
        Assert.AreEqual(reference, GetShifted(ws => ws.Row(20).InsertRowsAbove(1)));
        Assert.AreEqual(rowInsert, GetShifted(ws => ws.Row(1).InsertRowsAbove(1)));
        Assert.AreEqual(columnInsert, GetShifted(ws => ws.Column(1).InsertColumnsBefore(1)));
        Assert.AreEqual(rowDelete, GetShifted(ws => ws.Row(2).Delete()));

        string GetShifted(Action<IXLWorksheet> shift)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet("Sheet");
            var formulaSheet = wb.AddWorksheet("Formula");
            formulaSheet.Cell("A1").FormulaA1 = $"SUM(Sheet!{reference})";
            shift(ws);
            var formula = formulaSheet.Cell("A1").FormulaA1;
            return formula["SUM(Sheet!".Length..^1];
        }
    }

    [Test]
    [Issue("247")]
    public void Load_reads_references_with_any_order_of_the_corners()
    {
        using var stream = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = CreateSheet(wb, "Sheet");
            ws.Range("A1:B3").Merge();
            ws.Range("D1:E3").AddConditionalFormat().WhenIsBlank().Font.SetBold();
            ws.Range("G1:H3").SetAutoFilter();
            wb.SaveAs(stream);
        }

        using (var package = SpreadsheetDocument.Open(stream, true))
        {
            var worksheet = package.WorkbookPart!.WorksheetParts.Single().Worksheet!;
            worksheet.Descendants<MergeCell>().Single().Reference = "B1:A3";
            worksheet.Descendants<ConditionalFormatting>().Single().SequenceOfReferences = new ListValue<StringValue>([new StringValue("E3:D1")]);
            worksheet.Descendants<AutoFilter>().Single().Reference = "G3:H1";
            worksheet.Save();
        }

        using var loaded = new XLWorkbook(stream);
        var sheet = loaded.Worksheet("Sheet");
        Assert.AreEqual("A1:B3", sheet.MergedRanges.Single().RangeAddress.ToString());
        Assert.AreEqual("D1:E3", sheet.ConditionalFormats.Single().Range.RangeAddress.ToString());
        Assert.AreEqual("G1:H3", sheet.AutoFilter.Range.RangeAddress.ToString());
    }

    [Test]
    [Issue("247")]
    public void Filter_of_a_table_with_one_row_does_not_get_the_row_above_the_table()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A3").InsertTable(new[] { new { Value = 1 } }, "Table");
        var table = ws.Table("Table");
        table.ShowTotalsRow = true;
        var filter = table.AutoFilter;
        Assert.AreEqual("A3:A4", filter.Range.RangeAddress.ToString());
        table.ShowHeaderRow = false;
        ws.Row(4).Delete();
        Assert.AreEqual("A4:A4", table.RangeAddress.ToString());

        table.ShowTotalsRow = true;

        Assert.AreEqual("A4:A4", filter.Range.RangeAddress.ToString());
    }

    private static IXLWorksheet CreateSheet(XLWorkbook wb, string name)
    {
        var ws = wb.AddWorksheet(name);
        for (var row = 1; row <= 3; ++row)
        {
            ws.Cell(row, 1).Value = row;
            ws.Cell(row, 2).Value = row * 10;
        }

        return ws;
    }

    private static object Change(IXLRange range, Action change)
    {
        change();
        return range.RangeAddress.ToString();
    }

    private static string GetAddresses(IEnumerable<IXLRangeBase> ranges)
    {
        return string.Join(",", ranges.Select(range => range.RangeAddress.ToString()));
    }
}
