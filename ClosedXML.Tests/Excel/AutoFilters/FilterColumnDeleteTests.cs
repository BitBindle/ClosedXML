using System;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.AutoFilters;

/// <summary>
/// Excel shows the rows again that only the filter of a deleted column hides.
/// </summary>
[TestFixture]
public class FilterColumnDeleteTests
{
    // The filter shows the rows with the number 1 and the letter "x". It hides the rows 4 and 6.
    // The delete of the first column in a sheet is recorded in Excel 16 for Windows. The other results are not recorded.
    [TestCase(false, "B:B", "4:4", "B2:C6", "6")]
    [TestCase(true, "B:B", "4:4", "B2:C6", "6")]
    [TestCase(false, "C:C", "6:6", "B2:C6", "4")]
    [TestCase(true, "C:C", "6:6", "B2:C6", "4")]
    [TestCase(false, "D:D", "", "B2:C6", "4,6")]
    [TestCase(false, "A:A", "", "A2:C6", "4,6")]
    [TestCase(false, "E:E", "", "B2:D6", "4,6")]
    [TestCase(false, "B:C", "4:4,6:6", "B2:B6", "")]
    [TestCase(false, "A:B", "4:4", "A2:B6", "6")]
    [TestCase(false, "B2:B6", "4:4", "B2:C6", "6")]
    [TestCase(false, "B2:B5", "", "B2:D6", "4,6")]
    public void Delete_of_a_column_shows_the_rows_that_match_the_other_conditions(bool isTable, string deleted, string shown, string filterArea, string hiddenRows)
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb, isTable);
        Assert.AreEqual("4,6", GetHiddenRows(ws));

        ws.Range(deleted).Delete(XLShiftDeletedCells.ShiftCellsLeft);

        var filter = isTable ? ws.Tables.Single().AutoFilter : ws.AutoFilter;
        Assert.AreEqual(filterArea, filter.Range.RangeAddress.ToString());
        Assert.AreEqual(hiddenRows, GetHiddenRows(ws));
        foreach (var rows in shown.Split(',', StringSplitOptions.RemoveEmptyEntries))
            Assert.IsFalse(ws.Range(rows).FirstRow().WorksheetRow().IsHidden);
    }

    [Test]
    [Issue("221")]
    public void Delete_of_one_column_after_the_other_shows_all_rows()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb, isTable: false);

        ws.Columns("B:C").Delete();

        Assert.IsEmpty(GetHiddenRows(ws));
    }

    [Test]
    public void Formula_that_ignores_hidden_rows_uses_the_shown_rows()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb, isTable: false);
        ws.Cell("H1").FormulaA1 = "SUBTOTAL(103,C3:C6)";
        Assert.AreEqual(2, ws.Cell("H1").Value);

        ws.Column("B").Delete();

        Assert.AreEqual(3, ws.Cell("G1").Value);
    }

    [Test]
    public void Average_filter_of_a_different_column_uses_its_own_cells()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb, isTable: false);
        ws.AutoFilter.Column(2).Clear();
        ws.AutoFilter.Column(3).AboveAverage();
        Assert.AreEqual("3,4", GetHiddenRows(ws));

        ws.Column("B").Delete();

        // The average is 25, so the numbers 10 and 20 do not match.
        Assert.AreEqual("3,4", GetHiddenRows(ws));
        ws.AutoFilter.Column(1).AddFilter("y");
        Assert.AreEqual("3,4,5", GetHiddenRows(ws));
        ws.Column("C").Delete();
        Assert.AreEqual("3,4,5", GetHiddenRows(ws));
    }

    [Test]
    public void Row_in_the_filter_of_a_table_next_to_it_stays_hidden()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb, isTable: true);
        ws.Cell("F2").InsertData(new object[] { "Other", 1, 1, 2, 2 });
        var otherTable = ws.Range("F2:F4").CreateTable("OtherTable");
        otherTable.AutoFilter.Column(1).AddFilter(2);
        Assert.AreEqual("3,4,6", GetHiddenRows(ws));

        ws.Range("B1:B10").Delete(XLShiftDeletedCells.ShiftCellsLeft);

        // The row 3 has no number 2 in the other table, and this table also has the row 4.
        Assert.AreEqual("3,4,6", GetHiddenRows(ws));
    }

    [Test]
    public void Row_is_shown_if_the_delete_also_removes_the_condition_of_the_table_next_to_it()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb, isTable: true);
        ws.Cell("E2").InsertData(new[] { new object[] { "Other", "Text" }, [1, "a"], [1, "b"], [2, "c"], [2, "d"] });
        var otherTable = ws.Range("E2:F6").CreateTable("OtherTable");
        otherTable.AutoFilter.Column(1).AddFilter(1);

        // The second filter shows the row 4, because a filter does not know why a row is hidden.
        ws.Row(4).Hide();
        Assert.AreEqual("4,5,6", GetHiddenRows(ws));

        ws.Range("C1:E10").Delete(XLShiftDeletedCells.ShiftCellsLeft);

        // The first table keeps its condition for the number 1. The row 6 has this number.
        Assert.IsFalse(otherTable.AutoFilter.Column(1).FilterType != XLFilterType.None);
        Assert.AreEqual("4", GetHiddenRows(ws));
    }

    [TestCase("""<x:colorFilter dxfId="0" />""", false)]
    [TestCase("""<x:iconFilter iconSet="3Arrows" iconId="1" />""", false)]
    [TestCase("""<x:dynamicFilter type="thisMonth" />""", false)]
    [TestCase("""<x:iconFilter iconSet="3Arrows" iconId="1" />""", true)]
    public void Rows_stay_hidden_if_a_condition_that_stays_is_only_stored(string condition, bool isTable)
    {
        using var file = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = CreateSheet(wb, isTable);
            ws.Range("H1:H2").AddConditionalFormat().WhenIsBlank().Fill.SetBackgroundColor(XLColor.Red);
            wb.SaveAs(file);
        }

        // The second column gets a condition that ClosedXML can't apply.
        PackageEditor.Edit(file, isTable ? "xl/tables/table1.xml" : "xl/worksheets/sheet1.xml", xml =>
        {
            var changed = Regex.Replace(xml, "(<x:filterColumn colId=\"1\"[^>]*>).*?(</x:filterColumn>)", "$1" + condition + "$2", RegexOptions.Singleline);
            Assert.AreNotEqual(xml, changed);
            return changed;
        });

        using var loaded = new XLWorkbook(file);
        var sheet = loaded.Worksheet(1);
        Assert.AreEqual("4,6", GetHiddenRows(sheet));

        sheet.Range("B1:B10").Delete(XLShiftDeletedCells.ShiftCellsLeft);

        Assert.AreEqual("4,6", GetHiddenRows(sheet));
        var filter = isTable ? sheet.Tables.Single().AutoFilter : sheet.AutoFilter;
        Assert.AreNotEqual(XLFilterType.None, filter.Column(1).FilterType);
    }

    [Test]
    public void Delete_accepts_a_condition_of_a_filter_without_a_range()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.AutoFilter.Column(1).AddFilter(1, reapply: false);

        Assert.DoesNotThrow(() => ws.Column("H").Delete());
        Assert.DoesNotThrow(() => ws.Column("A").Delete());
    }

    [Test]
    public void Rows_of_a_table_without_a_header_row_stay_hidden()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb, isTable: true);
        ws.Tables.Single().ShowHeaderRow = false;
        Assert.AreEqual("4,6", GetHiddenRows(ws));

        ws.Range("B3:B6").Delete(XLShiftDeletedCells.ShiftCellsLeft);

        // No result of Excel is recorded for such a table.
        Assert.AreEqual("4,6", GetHiddenRows(ws));
    }

    private static string GetHiddenRows(IXLWorksheet ws) =>
        string.Join(",", Enumerable.Range(1, 10).Where(row => ws.Row(row).IsHidden));

    private static IXLWorksheet CreateSheet(XLWorkbook wb, bool isTable)
    {
        var ws = wb.AddWorksheet();
        ws.Cell("B2").InsertData(new[]
        {
            new object[] { "Number", "Letter", "Amount" }, [1, "x", 10], [2, "x", 20], [1, "x", 30], [1, "y", 40]
        });
        var range = ws.Range("B2:D6");
        var filter = isTable ? range.CreateTable().AutoFilter : range.SetAutoFilter();
        filter.Column(1).AddFilter(1);
        filter.Column(2).AddFilter("x");
        return ws;
    }
}
