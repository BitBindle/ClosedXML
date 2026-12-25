using System;
using System.Linq;
using ClosedXML.Excel;
using ClosedXML.Tests.Utils;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.Tables;

/// <summary>
/// Tests for changes of a field: its name in the cell and in the table part, and its total.
/// </summary>
[TestFixture]
public class TableFieldChangeTests
{
    [TestCase(true)]
    [TestCase(false)]
    [Issue("230")]
    public void Total_without_a_function_has_no_formula(bool isCustom)
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb);
        table.ShowTotalsRow = true;
        var field = table.Field("A");
        if (isCustom)
            field.TotalsRowFormulaA1 = "1+1";
        else
            field.TotalsRowFunction = XLTotalsRowFunction.Sum;

        field.TotalsRowFunction = XLTotalsRowFunction.None;

        var cell = table.Worksheet.Cell("A5");
        Assert.AreEqual((false, Blank.Value), (cell.HasFormula, cell.Value));
    }

    [Test]
    [Issue("230")]
    public void Total_without_a_function_keeps_its_label()
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb);
        table.ShowTotalsRow = true;
        table.Field("A").TotalsRowLabel = "Total";

        table.Field("A").TotalsRowFunction = XLTotalsRowFunction.None;

        Assert.AreEqual("Total", table.Worksheet.Cell("A5").Value);
        Assert.AreEqual("Total", table.Field("A").TotalsRowLabel);
    }

    [TestCase("'x", "x")]
    [TestCase("''x", "'x")]
    [Issue("230")]
    public void Name_with_a_quote_prefix_is_the_same_in_the_cell_and_the_table(string name, string expected)
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb);
        table.Field("A").Name = name;

        // The write of the header row must not remove a quote again.
        table.ShowHeaderRow = false;
        table.ShowHeaderRow = true;

        Assert.AreEqual((expected, (XLCellValue)expected), (table.Field(0).Name, table.Worksheet.Cell("A1").Value));
        using var file = PackageEditor.Save(wb);
        using var loaded = new XLWorkbook(file);
        Assert.AreEqual((expected, (XLCellValue)expected), (loaded.Table("T").Field(0).Name, loaded.Worksheet("S").Cell("A1").Value));
    }

    [Test]
    [Issue("230")]
    public void Name_with_only_a_quote_prefix_is_empty()
    {
        using var wb = new XLWorkbook();
        var field = CreateTable(wb).Field("A");

        Assert.Throws<ArgumentException>(() => field.Name = "'");
        Assert.AreEqual("A", field.Name);
    }

    private static readonly TestCaseData[] Copies =
    [
        Copy("cell", ws => ws.Cell("A1").CopyTo(ws.Cell("B1")), "A", "A2"),
        Copy("cell to the left", ws => ws.Cell("B1").CopyTo(ws.Cell("A1")), "B2", "B"),
        Copy("range", ws => ws.Range("A1:A4").CopyTo(ws.Cell("B1")), "A", "A2"),
        Copy("two equal texts", ws =>
        {
            ws.Range("K1:L1").Value = "x";
            ws.Range("K1:L1").CopyTo(ws.Cell("A1"));
        }, "x", "x2"),
        Copy("text with a number and equal text", ws =>
        {
            ws.Cell("A1").Value = "B2";
            ws.Cell("A1").CopyTo(ws.Cell("B1"));
        }, "B2", "B22"),
        Copy("text that is the next number", ws =>
        {
            ws.Cell("C1").InsertData(new object[] { "x" });
            ws.Table("T").Resize("A1:C4");
            ws.Range("K1:L1").Value = "x";
            ws.Cell("M1").Value = "x2";
            ws.Range("K1:M1").CopyTo(ws.Cell("A1"));
        }, "x", "x3", "x2"),
        Copy("number", ws =>
        {
            ws.Cell("A1").Value = 5;
            ws.Cell("K1").Value = 5;
            ws.Cell("K1").CopyTo(ws.Cell("B1"));
        }, "5", "52"),
        Copy("row", ws =>
        {
            ws.Range("A3:B3").Value = "y";
            ws.Row(3).CopyTo(ws.Row(1));
        }, "y", "y2"),
    ];

    private static TestCaseData Copy(string name, Action<IXLWorksheet> copy, params string[] expected) => new TestCaseData(copy, expected).SetArgDisplayNames(name);

    [TestCaseSource(nameof(Copies))]
    [Issue("230")]
    public void Copy_over_a_header_cell_gives_the_field_a_unique_name(Action<IXLWorksheet> copy, string[] expected)
    {
        using var wb = new XLWorkbook();
        var ws = CreateTable(wb).Worksheet;

        copy(ws);

        CollectionAssert.AreEqual(expected, ws.Table("T").Fields.Select(f => f.Name));
        CollectionAssert.AreEqual(expected, ws.Range(1, 1, 1, expected.Length).Cells().Select(c => c.Value.GetText()));
        using var file = PackageEditor.Save(wb);
        using var loaded = new XLWorkbook(file);
        CollectionAssert.AreEqual(expected, loaded.Table("T").Fields.Select(f => f.Name));
    }

    [TestCase("A1:B3")]
    [TestCase("A1:C3")]
    [Issue("230")]
    public void Resize_to_fewer_rows_removes_the_old_totals(string newRange)
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb);
        var ws = table.Worksheet;
        ws.Cell("A7").Value = "below";
        table.ShowTotalsRow = true;
        table.Field("A").TotalsRowFunction = XLTotalsRowFunction.Sum;
        table.Field("B").TotalsRowFormulaA1 = "MAX([B])";

        table.Resize(newRange);

        CollectionAssert.AreEqual(new[] { "SUBTOTAL(109,[A])", "MAX([B])" }, table.Fields.Take(2).Select(f => f.TotalsRowFormulaA1));
        Assert.AreEqual((3, 1), (ws.Cell("A3").Value.GetNumber(), ws.Cell("B3").Value.GetNumber()));
        CollectionAssert.AreEqual(new[] { "A3", "B3" }, ws.CellsUsed(c => c.HasFormula).Select(c => c.Address.ToString()));
        Assert.IsTrue(ws.Range("A6:B6").IsEmpty());
        Assert.AreEqual("below", ws.Cell("A9").Value);
    }

    [TestCase("A1:A5")]
    [TestCase("A1:A3")]
    [Issue("230")]
    public void Resize_to_fewer_columns_removes_the_function_of_the_removed_column(string newRange)
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb);
        table.ShowTotalsRow = true;
        table.Field("B").TotalsRowFunction = XLTotalsRowFunction.Sum;

        table.Resize(newRange);

        Assert.IsFalse(table.Worksheet.Column(2).CellsUsed(c => c.HasFormula).Any());
    }

    [Test]
    [Issue("230")]
    public void Resize_to_fewer_columns_keeps_the_formula_of_the_user()
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb);
        table.ShowTotalsRow = true;
        table.Field("B").TotalsRowFormulaA1 = "1+1";

        table.Resize("A1:A5");

        Assert.AreEqual("1+1", table.Worksheet.Cell("B5").FormulaA1);
    }

    [TestCase(true)]
    [TestCase(false)]
    [Issue("230")]
    public void Table_that_the_sheet_does_not_list_moves_its_hidden_total(bool isRemoved)
    {
        using var wb = new XLWorkbook();
        var table = CreateUnlistedTable(wb, isRemoved);
        var ws = table.Worksheet;
        table.ShowTotalsRow = true;
        table.Field("B").TotalsRowFormulaA1 = "SUM(B2:B4)+Other!A1";
        table.ShowTotalsRow = false;
        var otherSheet = wb.AddWorksheet("Other");

        ws.Row(1).InsertRowsAbove(1);
        otherSheet.Name = "New";
        table.ShowTotalsRow = true;

        Assert.AreEqual("SUM(B3:B5)+New!A1", table.Field("B").TotalsRowFormulaA1);
    }

    [TestCase(true)]
    [TestCase(false)]
    [Issue("230")]
    public void Table_that_the_sheet_does_not_list_moves_its_fields_without_a_header_row(bool isRemoved)
    {
        using var wb = new XLWorkbook();
        var table = CreateUnlistedTable(wb, isRemoved);
        table.ShowHeaderRow = false;

        table.Worksheet.Column(1).Delete();

        CollectionAssert.AreEqual(new[] { "B" }, table.Fields.Select(f => f.Name));
    }

    private static IXLTable CreateUnlistedTable(XLWorkbook wb, bool isRemoved)
    {
        var table = CreateTable(wb);
        var ws = table.Worksheet;
        ws.Tables.Remove("T");
        return isRemoved ? table : ws.Range("A1:B4").AsTable("Unlisted");
    }

    private static IXLTable CreateTable(XLWorkbook wb, string sheetName = "S")
    {
        return wb.AddWorksheet(sheetName).Cell("A1").InsertData(new object[] { ("A", "B"), (3, 1), (1, 2), (2, 3) }).CreateTable("T");
    }
}
