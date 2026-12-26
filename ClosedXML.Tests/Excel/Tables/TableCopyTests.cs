using System;
using System.IO;
using System.Linq;
using ClosedXML.Excel;
using DocumentFormat.OpenXml.Packaging;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.Tables;

[TestFixture]
public class TableCopyTests
{
    [Test]
    [Issue("235")]
    public void Copy_in_the_same_workbook_gets_a_unique_name()
    {
        using var wb = new XLWorkbook();
        var table = AddTable(wb);
        wb.DefinedNames.Add("Sales1", "Data!$A$1");

        var first = table.CopyTo(wb.AddWorksheet());
        var second = table.CopyTo(wb.AddWorksheet());

        Assert.AreEqual(("Sales", "Sales2", "Sales3"), (table.Name, first.Name, second.Name));
        using var ms = new MemoryStream();
        wb.SaveAs(ms, validate: true);
        using var loaded = new XLWorkbook(ms);
        CollectionAssert.AreEqual(new[] { "Sales", "Sales2", "Sales3" }, loaded.Worksheets.Select(ws => ws.Tables.Single().Name).ToList());
    }

    [TestCase(false, "Sales")]
    [TestCase(true, "Sales1")]
    [Issue("235")]
    public void Copy_in_a_different_workbook_keeps_a_name_that_is_not_used(bool isUsed, string expectedName)
    {
        using var wb = new XLWorkbook();
        using var otherWorkbook = new XLWorkbook();
        if (isUsed)
            AddTable(otherWorkbook);

        var copy = AddTable(wb).CopyTo(otherWorkbook.AddWorksheet());

        Assert.AreEqual(expectedName, copy.Name);
    }

    [Test]
    [Issue("235")]
    public void Copied_formulas_use_the_new_name_of_the_table([Values] bool isTotalsRowHidden)
    {
        using var wb = new XLWorkbook();
        var table = AddTable(wb);
        table.Worksheet.Range("D1:E3").CreateTable("Other");
        table.Worksheet.Cell("B2").FormulaA1 = "SUM(Sales[A])+ROWS(Other[])";
        table.Worksheet.Range("B3:B3").FormulaArrayA1 = "SUM(Sales[A]*2)";
        table.ShowTotalsRow = true;
        table.Field("B").TotalsRowFormulaA1 = "MAX(Sales[A])";
        table.ShowTotalsRow = !isTotalsRowHidden;
        var target = wb.AddWorksheet();
        target.Cell("H1").FormulaA1 = "SUM(Sales[A])";

        var copy = table.CopyTo(target);
        copy.ShowTotalsRow = true;
        target.Cell("A2").Value = 100;

        Assert.AreEqual("SUM(Sales1[A])+ROWS(Other[])", target.Cell("B2").FormulaA1);
        Assert.AreEqual("SUM(Sales1[A]*2)", target.Cell("B3").FormulaA1);
        Assert.AreEqual("MAX(Sales1[A])", copy.Field("B").TotalsRowFormulaA1);
        Assert.AreEqual((212, 420, 100), (target.Cell("B2").Value, target.Cell("B3").Value, target.Cell("B7").Value));

        // The other cells of the target and the first table do not change.
        Assert.AreEqual("SUM(Sales[A])", target.Cell("H1").FormulaA1);
        Assert.AreEqual("SUM(Sales[A])+ROWS(Other[])", table.Worksheet.Cell("B2").FormulaA1);
    }

    [Test]
    [Issue("235")]
    public void Copy_hides_the_rows_that_the_filter_hides([Values] bool isOtherWorkbook)
    {
        using var wb = new XLWorkbook();
        using var otherWorkbook = new XLWorkbook();
        var table = AddTable(wb);
        table.AutoFilter.Column(1).AddFilter(20);
        var target = (isOtherWorkbook ? otherWorkbook : wb).AddWorksheet();
        target.Cell("D1").FormulaA1 = "SUBTOTAL(9,A2:A6)";
        target.Cell("D2").Value = "Beside a visible row";
        Assert.AreEqual(0, target.Cell("D1").Value);

        var copy = table.CopyTo(target);

        CollectionAssert.AreEqual(new[] { 3, 4, 5, 6 }, GetHiddenRows(target));
        Assert.AreEqual(XLFilterType.Regular, copy.AutoFilter.Column(1).FilterType);
        Assert.AreEqual(20, target.Cell("D1").Value);

        target.Row(4).Unhide();
        copy.AutoFilter.Reapply();
        CollectionAssert.AreEqual(new[] { 3, 4, 5, 6 }, GetHiddenRows(target));
    }

    [Test]
    [Issue("198")]
    public void Copy_of_a_table_without_a_header_row_hides_the_rows_that_the_filter_hides()
    {
        using var wb = new XLWorkbook();
        var table = AddTable(wb);
        table.AutoFilter.Column(1).AddFilter(30);
        table.ShowHeaderRow = false;
        var hiddenRows = GetHiddenRows(table.Worksheet);
        CollectionAssert.Contains(hiddenRows, 2);
        var target = wb.AddWorksheet();

        var copy = table.CopyTo(target);

        CollectionAssert.AreEqual(hiddenRows, GetHiddenRows(target));
        copy.ShowHeaderRow = true;
        CollectionAssert.AreEqual(hiddenRows, GetHiddenRows(target));
    }

    [TestCase("D3", true)]
    [TestCase("D2", false)]
    [TestCase("D7", false)]
    [Issue("235")]
    public void Copy_does_not_hide_a_cell_beside_the_table(string otherCell, bool isBesideHiddenRow)
    {
        using var wb = new XLWorkbook();
        var table = AddTable(wb);
        table.AutoFilter.Column(1).AddFilter(20);
        var target = wb.AddWorksheet();
        target.Cell(otherCell).Value = "x";

        var copy = table.CopyTo(target);

        CollectionAssert.AreEqual(isBesideHiddenRow ? Array.Empty<int>() : new[] { 3, 4, 5, 6 }, GetHiddenRows(target));
        Assert.AreEqual(isBesideHiddenRow ? XLFilterType.None : XLFilterType.Regular, copy.AutoFilter.Column(1).FilterType);
        Assert.IsTrue(copy.ShowAutoFilter);
    }

    [Test]
    [Issue("235")]
    public void Copy_does_not_hide_a_cell_before_the_first_column_of_the_table()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("B1").InsertData(new object[] { ("A", "B"), (20, 1), (30, 2) });
        var table = ws.Range("B1:C3").CreateTable("Sales");
        table.AutoFilter.Column(1).AddFilter(20);
        var target = wb.AddWorksheet();
        target.Cell("A3").Value = "x";

        var copy = table.CopyTo(target);

        Assert.IsEmpty(GetHiddenRows(target));
        Assert.AreEqual(XLFilterType.None, copy.AutoFilter.Column(1).FilterType);
    }

    [Test]
    [Issue("235")]
    public void Copy_does_not_hide_a_row_that_no_filter_hides()
    {
        using var wb = new XLWorkbook();
        var table = AddTable(wb);
        table.Worksheet.Row(3).Hide();
        var target = wb.AddWorksheet();

        table.CopyTo(target);

        Assert.IsEmpty(GetHiddenRows(target));
    }

    [Test]
    [Issue("256")]
    public void Copy_that_overlaps_another_entity_does_not_change_the_target([Values] bool isTable)
    {
        using var wb = new XLWorkbook();
        var table = AddTable(wb);
        var target = wb.AddWorksheet();
        target.Cell("B3").InsertData(new object[] { ("C", "D"), ("x", "y") });
        if (isTable)
            target.Range("B3:C4").CreateTable("Other");
        else
            target.Range("B3:C4").SetAutoFilter();

        Assert.Throws<InvalidOperationException>(() => table.CopyTo(target));

        CollectionAssert.AreEqual(new[] { "C", "D", "x", "y" }, target.CellsUsed().Select(cell => cell.GetText()).ToList());
        CollectionAssert.AreEqual(isTable ? new[] { "C", "D" } : Array.Empty<string>(), target.Tables.SelectMany(t => t.Fields).Select(field => field.Name).ToList());
    }

    [Test]
    [Issue("256")]
    public void Copy_that_overlaps_blank_cells_of_a_table_does_not_change_the_target([Values] bool isCopyBlank)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var table = ws.Range("A5:B8").CreateTable("Sales");
        if (isCopyBlank)
            table.ShowHeaderRow = false;

        var target = wb.AddWorksheet();
        target.Range("A1:B10").CreateTable("Other");
        target.Cell("A6").Style.Font.Bold = true;

        Assert.Throws<InvalidOperationException>(() => table.CopyTo(target));

        Assert.AreEqual("A1:B1", target.RangeUsed()!.RangeAddress.ToString());
        Assert.IsTrue(target.Cell("A6").Style.Font.Bold);
        Assert.AreEqual("Other", target.Tables.Single().Name);
    }

    /// <summary>
    /// The formula of a data table has no text, and a copy has only the values.
    /// </summary>
    [Test]
    [Issue("230")]
    public void Copy_of_a_table_with_a_data_table_has_the_values()
    {
        using var wb = new XLWorkbook();
        var ws = (XLWorksheet)wb.AddWorksheet();
        var table = ws.Cell("A1").InsertData(new object[] { ("A", "B", "C"), (3, 1, 7), (1, 2, 8) }).CreateTable("T");
        ws.Internals.CellsCollection.FormulaSlice.Set(new Point(2, 2), XLCellFormula.DataTable1D(Area.Parse("B2:C3"), new Point(1, 1), false, true));

        var copy = table.CopyTo(wb.AddWorksheet());

        Assert.False(copy.Worksheet.Cell("B2").HasFormula);
        Assert.AreEqual(8, copy.Worksheet.Cell("C3").Value);
    }

    /// <summary>
    /// The rules that are not a copy can use the source table.
    /// </summary>
    [Test]
    [Issue("342")]
    public void Copied_rules_refer_to_the_copy()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var table = ws.Cell("A1").InsertData(new object[] { "A", 1, 2 }).CreateTable("T");
        ws.Range("A2:A3").AddConditionalFormat().WhenIsTrue("SUM(INDIRECT(\"T[A]\"))>T[[#This Row],[A]]").Fill.SetBackgroundColor(XLColor.Red);
        ws.Range("A2:A3").CreateDataValidation().Custom("T[[#This Row],[A]]>0");

        // A part of the other data validation is in the area of the copy.
        var target = wb.AddWorksheet();
        target.Range("A2:B3").AddConditionalFormat().WhenIsTrue("B2>MAX(T[A])").Fill.SetBackgroundColor(XLColor.Blue);
        target.Range("A3:A9").CreateDataValidation().Custom("A3<MAX(T[A])");

        var copy = table.CopyTo(target);

        Assert.AreEqual("T_1", copy.Name);
        CollectionAssert.AreEqual(
            new[] { "C2>MAX(T[A])", "SUM(INDIRECT(\"T[A]\"))>T_1[[#This Row],[A]]" },
            target.ConditionalFormats.Select(rule => rule.Values[1].Value));
        CollectionAssert.AreEqual(
            new[] { ("A4:A9", "A4<MAX(T[A])"), ("A2:A3", "T_1[[#This Row],[A]]>0") },
            target.DataValidations.Select(rule => (rule.Ranges.Single().RangeAddress.ToString(), rule.MinValue)));

        // The rules of the source do not change.
        Assert.AreEqual("T[[#This Row],[A]]>0", ws.DataValidations.Single().MinValue);
        StringAssert.EndsWith(">T[[#This Row],[A]]", ws.ConditionalFormats.Single().Values[1].Value);
    }

    [Test]
    [Issue("342")]
    public void Copied_rules_keep_the_name_in_a_different_workbook()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var table = ws.Cell("A1").InsertData(new object[] { "A", 1, 2 }).CreateTable("T");
        ws.Range("A2:A3").CreateDataValidation().Custom("T[[#This Row],[A]]>0");
        using var target = new XLWorkbook();

        var copy = table.CopyTo(target.AddWorksheet());

        Assert.AreEqual("T", copy.Name);
        Assert.AreEqual("T[[#This Row],[A]]>0", copy.Worksheet.DataValidations.Single().MinValue);
    }

    [Test]
    [Issue("256")]
    public void New_table_cannot_overlap_blank_cells_of_a_table()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Range("A1:B10").CreateTable("Other");

        Assert.Throws<InvalidOperationException>(() => ws.Range("B8:C12").CreateTable());
        Assert.Throws<InvalidOperationException>(() => ws.Range("B8:C12").AsTable());
        Assert.Throws<InvalidOperationException>(() => ws.Range("B8:C12").SetAutoFilter());

        Assert.AreEqual("Other", ws.Tables.Single().Name);
        Assert.IsFalse(ws.AutoFilter.IsEnabled);
    }

    [Test]
    [Issue("256")]
    public void Load_accepts_tables_whose_blank_cells_overlap()
    {
        using var ms = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet();
            ws.Range("A1:B10").CreateTable("Other");
            ws.Range("D4:E8").CreateTable("WithoutHeader").ShowHeaderRow = false;
            wb.SaveAs(ms);
        }

        using (var package = SpreadsheetDocument.Open(ms, true))
        {
            var part = package.WorkbookPart!.WorksheetParts.Single().TableDefinitionParts.Single(p => p.Table!.Name == "WithoutHeader");
            part.Table!.Reference = "A5:B8";
        }

        ms.Position = 0;
        using var loaded = new XLWorkbook(ms);
        CollectionAssert.AreEquivalent(new[] { "Other", "WithoutHeader" }, loaded.Worksheets.Single().Tables.Select(table => table.Name));
    }

    [Test]
    [Issue("235")]
    public void Copy_of_a_table_with_equal_header_texts_does_not_change_the_target()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new object[] { ("A", "A"), (1, 2) });
        var table = ws.Range("A1:B2").CreateTable();
        var target = wb.AddWorksheet();

        Assert.Throws<ArgumentException>(() => table.CopyTo(target));

        Assert.IsNull(target.RangeUsed());
        Assert.IsEmpty(target.Tables);
    }

    [Test]
    [Issue("235")]
    public void Copy_does_not_hide_a_sparkline_beside_the_table()
    {
        using var wb = new XLWorkbook();
        var table = AddTable(wb);
        table.AutoFilter.Column(1).AddFilter(20);
        var target = wb.AddWorksheet();
        target.SparklineGroups.Add("D3", "F10:H10");

        table.CopyTo(target);

        Assert.IsEmpty(GetHiddenRows(target));
    }

    [Test]
    [Issue("312")]
    public void Copy_ends_if_a_header_cell_can_not_have_the_name_of_its_field([Values] bool merged, [Values] bool copySheet)
    {
        using var wb = new XLWorkbook();
        var table = AddTable(wb);
        var ws = table.Worksheet;
        if (merged)
        {
            ws.Range("A1:B1").Merge();
            table.Field(1).Name = "Name";
        }
        else
        {
            // The cell does not keep the quote prefix in its text.
            table.Field(0).Name = "'Name";
        }

        var copy = copySheet ? ws.CopyTo("Copy").Tables.Single() : table.CopyTo(wb.AddWorksheet("Copy"));

        // The names of the copy are the texts of its cells.
        var headerTexts = copy.Worksheet.Range("A1:B1").Cells().Select(cell => cell.Value.ToString()).ToList();
        CollectionAssert.AreEqual(headerTexts, copy.Fields.Select(field => field.Name).ToList());
        Assert.AreEqual(ws.Cell("A1").Value.ToString(), headerTexts[0]);
    }

    private static IXLTable AddTable(XLWorkbook wb)
    {
        var ws = wb.AddWorksheet("Data");
        ws.Cell("A1").InsertData(new object[] { ("A", "B"), (20, 1), (30, 2), (40, 3), (30, 4), (10, 5) });
        return ws.Range("A1:B6").CreateTable("Sales");
    }

    private static int[] GetHiddenRows(IXLWorksheet ws)
    {
        return ws.Rows(1, 10).Where(row => row.IsHidden).Select(row => row.RowNumber()).ToArray();
    }
}
