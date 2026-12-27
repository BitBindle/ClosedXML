using System.IO;
using System.Linq;
using ClosedXML.Excel;
using DocumentFormat.OpenXml.Packaging;
using NUnit.Framework;
using X14 = DocumentFormat.OpenXml.Office2010.Excel;

namespace ClosedXML.Tests.Excel.Worksheets;

/// <summary>
/// After a delete of a sheet, Excel changes the references to the sheet to <c>#REF!</c>.
/// </summary>
[TestFixture]
public class SheetDeleteTests
{
    [TestCase("Source!A1", "#REF!")]
    [TestCase("source!$A$1+B1", "#REF!+B1")]
    [TestCase("SUM(Source!A1:A3,Other!A1)", "SUM(#REF!,Other!A1)")]
    [TestCase("Source!Local*2", "#REF!*2")]
    [TestCase("SUM(Source!A1#)", "SUM(#REF!)")]
    [TestCase("SUM(Source!A1# Area)", "SUM(#REF! Area)")]
    [TestCase("\"Source!A1\"", "\"Source!A1\"")]
    [TestCase("Source2!A1", "Source2!A1")]
    [TestCase("A2", "A2")]
    [Issue("240")]
    public void Formula_of_a_cell_has_an_error_after_the_delete_of_its_sheet(string formula, string expected)
    {
        using var wb = CreateWorkbook();
        var cell = wb.Worksheet("Target").Cell("C5");
        cell.FormulaA1 = formula;

        wb.Worksheet("Source").Delete();

        Assert.AreEqual(expected, cell.FormulaA1);
    }

    [TestCase("SUM(Src[A])", "SUM(#REF!)")]
    [TestCase("SUM(src[[#Totals],[A]],Src[#Headers])", "SUM(#REF!,#REF!)")]
    [TestCase("ROWS(Src)", "ROWS(#REF!)")]
    [TestCase("SUM(Keep[A],Src[[A]:[B]])", "SUM(Keep[A],#REF!)")]
    [TestCase("SUM( Keep[ A ] )", "SUM( Keep[ A ] )")]
    [TestCase("LEN(\"Src[A]\")", "LEN(\"Src[A]\")")]
    [Issue("274")]
    public void Structured_reference_has_an_error_after_the_delete_of_the_sheet_of_its_table(string formula, string expected)
    {
        // Excel 16 gives this result for the first two formulas and for the defined name.
        using var wb = CreateWorkbook();
        CreateTable(wb.Worksheet("Source"), "Src");
        CreateTable(wb.Worksheet("Other"), "Keep");
        var ws = wb.Worksheet("Target");
        ws.Cell("C5").FormulaA1 = formula;
        ws.Cell("C6").FormulaA1 = "SUM(FromTable)";
        ws.Cell("C7").CreateDataValidation().Decimal.EqualTo("=SUM(Src[A])");
        ws.Cell("C8").AddConditionalFormat().WhenIsTrue("SUM(Src[A])>1").Font.SetBold();
        wb.DefinedNames.Add("FromTable", "Src[A]");
        wb.DefinedNames.Add("Kept", "Keep[A]");

        wb.Worksheet("Source").Delete();
        CreateTable(wb.AddWorksheet("Source"), "Src");

        Assert.AreEqual(expected, ws.Cell("C5").FormulaA1);
        Assert.AreEqual("SUM(FromTable)", ws.Cell("C6").FormulaA1);
        Assert.AreEqual(XLError.CellReference, ws.Cell("C6").Value);
        Assert.AreEqual("SUM(#REF!)", ws.Cell("C7").GetDataValidation().Value.TrimStart('='));
        Assert.AreEqual("SUM(#REF!)>1", ws.ConditionalFormats.Single().Values.Single().Value.Value);
        Assert.AreEqual("#REF!", wb.DefinedName("FromTable")!.RefersTo);
        Assert.AreEqual("Keep[A]", wb.DefinedName("Kept")!.RefersTo);
    }

    [Test]
    [Issue("274")]
    public void Range_of_sheets_ends_at_the_next_sheet_after_a_delete_of_its_first_or_last_sheet()
    {
        // Excel 16 gives this result.
        using var wb = CreateWorkbookWithSheets("First", "Middle", "Last");
        var formulas = new[] { "SUM(First:Last!A1)", "SUM(First:Middle!A1)", "SUM(Middle:Last!A1)", "SUM(First:First!A1)" };
        var ws = wb.Worksheet("Target");
        ws.Cell("B1").InsertData(formulas);
        foreach (var cell in ws.Range("B1:B4").Cells())
            cell.FormulaA1 = cell.GetText();

        wb.DefinedNames.Add("Range", "First:Last!$A$1");
        wb.Worksheet("First").Delete();
        CollectionAssert.AreEqual(new[] { "SUM(Middle:Last!A1)", "SUM(Middle!A1)", "SUM(Middle:Last!A1)", "SUM(#REF!)" }, GetFormulas());
        Assert.AreEqual("Middle:Last!$A$1", wb.DefinedName("Range")!.RefersTo);

        wb.Worksheet("Last").Delete();
        CollectionAssert.AreEqual(new[] { "SUM(Middle!A1)", "SUM(Middle!A1)", "SUM(Middle!A1)", "SUM(#REF!)" }, GetFormulas());
        Assert.AreEqual("Middle!$A$1", wb.DefinedName("Range")!.RefersTo);
        CollectionAssert.AreEqual(new XLCellValue[] { 2, 2, 2, XLError.CellReference }, ws.Cells("B1:B4").Select(cell => cell.Value));

        string[] GetFormulas() => ws.Cells("B1:B4").Select(cell => cell.FormulaA1).ToArray();
    }

    [TestCase("'Sheet 1:Sheet 4'!A1", "Sheet 1", "'Sheet 2:Sheet 4'!A1")]
    [TestCase("'Sheet 1:Sheet 4'!A1", "Sheet 4", "'Sheet 1:Sheet 3'!A1")]
    [TestCase("'Sheet 4:Sheet 1'!A1", "Sheet 1", "'Sheet 4:Sheet 2'!A1")]
    [TestCase("'Sheet 4:Sheet 1'!A1", "Sheet 4", "'Sheet 3:Sheet 1'!A1")]
    [TestCase("'Sheet 1:Sheet 4'!A1", "Sheet 2", "'Sheet 1:Sheet 4'!A1")]
    [TestCase("'Sheet 1:Sheet 4'!A1,'Sheet 2'!A1", "Sheet 2", "'Sheet 1:Sheet 4'!A1,#REF!")]
    [TestCase("'Sheet 1:Sheet 2'!A1", "Sheet 2", "'Sheet 1'!A1")]
    [TestCase("'Sheet 1:Other'!A1", "Sheet 1", "#REF!")]
    [Issue("274")]
    public void Range_of_sheets_changes_only_the_deleted_end(string formula, string deletedSheet, string expected)
    {
        using var wb = CreateWorkbookWithSheets("Sheet 1", "Sheet 2", "Sheet 3", "Sheet 4");
        var cell = wb.Worksheet("Target").Cell("B1");
        cell.FormulaA1 = $"SUM({formula})";

        wb.Worksheet(deletedSheet).Delete();

        Assert.AreEqual($"SUM({expected})", cell.FormulaA1);
    }

    [TestCase("SUM(First:Last!A1)", "SUM(Last!A1)")]
    [TestCase("SUM(First:Chart!A1)", "SUM(#REF!)")]
    [Issue("274")]
    public void Range_of_sheets_does_not_end_at_a_sheet_without_cells(string formula, string expected)
    {
        using var wb = new XLWorkbook();
        wb.AddWorksheet("First");
        wb.WorksheetsInternal.AddUnsupported(new XLWorkbook.UnsupportedSheet(wb, "Chart") { SheetId = 9, Position = 2 });
        wb.AddWorksheet("Last", 3);
        var cell = wb.AddWorksheet("Target", 4).Cell("B1");
        cell.FormulaA1 = formula;

        wb.Worksheet("First").Delete();

        Assert.AreEqual(expected, cell.FormulaA1);
    }

    [Test]
    [Issue("240")]
    public void Spill_of_a_deleted_cell_keeps_the_intersection_operator()
    {
        using var wb = CreateWorkbook();
        var ws = wb.Worksheet("Target");
        ws.Cell("C5").FormulaA1 = "SUM(H9# Area)";
        ws.Cell("C6").FormulaA1 = "SUM(XFD9# Area)";

        ws.Range("H9:H9").Delete(XLShiftDeletedCells.ShiftCellsUp);
        ws.Range("G9:G9").InsertColumnsBefore(1);

        Assert.AreEqual("SUM(#REF! Area)", ws.Cell("C5").FormulaA1);
        Assert.AreEqual("SUM(#REF! Area)", ws.Cell("C6").FormulaA1);
    }

    [Test]
    [Issue("240")]
    public void Spill_of_a_deleted_cell_keeps_the_intersection_operator_in_a_totals_row()
    {
        using var wb = CreateWorkbook();
        var ws = wb.Worksheet("Target");
        ws.Cell("K1").InsertData(new object[] { "Name", 1, 2 });
        var table = ws.Range("K1:K3").CreateTable("Totals");
        table.ShowTotalsRow = true;
        table.Field(0).TotalsRowFormulaA1 = "SUM(K1048576# Area)";

        table.Resize("K1:K3");

        Assert.AreEqual("SUM(#REF! Area)", ws.Cell("K3").FormulaA1);
    }

    [Test]
    [Issue("240")]
    public void Dynamic_array_formula_has_an_error_after_the_delete_of_its_sheet()
    {
        using var wb = CreateWorkbook();
        var ws = wb.Worksheet("Target");
        ws.Cell("C5").SetDynamicFormulaA1("Source!A1:A3");
        Assert.AreEqual(7, ws.Cell("C7").Value);

        wb.Worksheet("Source").Delete();

        Assert.AreEqual("#REF!", ws.Cell("C5").FormulaA1);
        Assert.AreEqual(XLError.CellReference, ws.Cell("C5").Value);
        Assert.AreEqual(Blank.Value, ws.Cell("C7").Value);
    }

    [Test]
    [Issue("240")]
    public void Data_table_does_not_change_after_the_delete_of_a_different_sheet()
    {
        using var wb = CreateWorkbook();
        var ws = (XLWorksheet)wb.Worksheet("Target");
        ws.SetDataTable(XLCellFormula.DataTable1D(Area.Parse("F5:G6"), new Point(1, 1), false, true));
        var formula = ws.Internals.CellsCollection.FormulaSlice.Get(new Point(5, 6));

        wb.Worksheet("Source").Delete();

        Assert.AreSame(formula, ws.Internals.CellsCollection.FormulaSlice.Get(new Point(5, 6)));
        Assert.AreEqual(new Point(1, 1), formula.Input1);
    }

    [Test]
    [Issue("240")]
    public void Format_of_a_pivot_table_has_an_error_after_the_delete_of_its_sheet()
    {
        using var wb = CreateWorkbook();
        var ws = (XLWorksheet)wb.Worksheet("Target");
        ws.Cell("H1").InsertData(new object[] { ("Name", "Value"), ("a", 1) });
        var pivotTable = (XLPivotTable)ws.PivotTables.Add("Pivot", ws.Cell("M1"), ws.Range("H1:I2"));
        var format = new XLConditionalFormat(ws, new XLAreaList(Area.Parse("N2:N3")));
        format.WhenIsTrue("=Source!A1=1").Fill.SetBackgroundColor(XLColor.Yellow);
        pivotTable.AddConditionalFormat(new XLPivotConditionalFormat(format));

        wb.Worksheet("Source").Delete();

        Assert.AreEqual("#REF!=1", format.Values[1].Value);
    }

    [Test]
    [Issue("240")]
    public void Delete_of_two_sheets_changes_the_references_to_both()
    {
        using var wb = CreateWorkbook();
        var cell = wb.Worksheet("Target").Cell("C5");
        cell.FormulaA1 = "Source!A1+Other!A1+Source2!A1";

        wb.Worksheet("Source").Delete();
        wb.Worksheet("Other").Delete();

        Assert.AreEqual("#REF!+#REF!+Source2!A1", cell.FormulaA1);
    }

    [Test]
    [Issue("240")]
    public void Delete_of_a_sheet_with_an_apostrophe_changes_the_formula()
    {
        using var wb = CreateWorkbook();
        wb.Worksheet("Source").Name = "It's";
        var cell = wb.Worksheet("Target").Cell("C5");
        cell.FormulaA1 = "'It''s'!A1";

        wb.Worksheet("It's").Delete();

        Assert.AreEqual("#REF!", cell.FormulaA1);
    }

    [Test]
    [Issue("240")]
    public void Value_of_a_formula_does_not_come_from_a_new_sheet_with_the_old_name()
    {
        using var wb = CreateWorkbook();
        var cell = wb.Worksheet("Target").Cell("C5");
        cell.FormulaA1 = "Source!A1";
        Assert.AreEqual(1, cell.Value);

        wb.Worksheet("Source").Delete();
        wb.AddWorksheet("Source").Cell("A1").Value = 7;

        Assert.AreEqual(XLError.CellReference, cell.Value);
    }

    [Test]
    [Issue("240")]
    public void Array_formula_has_an_error_after_the_delete_of_its_sheet()
    {
        using var wb = CreateWorkbook();
        var ws = wb.Worksheet("Target");
        ws.Range("C5:C6").FormulaArrayA1 = "Source!A1:A2*2";

        wb.Worksheet("Source").Delete();

        foreach (var cell in ws.Range("C5:C6").Cells())
        {
            Assert.AreEqual("#REF!*2", cell.FormulaA1);
            Assert.AreEqual("C5:C6", cell.FormulaReference.ToString());
            Assert.AreEqual(XLError.CellReference, cell.Value);
        }
    }

    [Test]
    [Issue("240")]
    public void Conditional_format_and_data_validation_have_an_error_after_the_delete_of_their_sheet()
    {
        using var wb = CreateWorkbook();
        var ws = wb.Worksheet("Target");
        ws.Range("A6:A7").AddConditionalFormat().WhenIsTrue("=Source!A1=1").Fill.SetBackgroundColor(XLColor.Red);
        ws.Cell("A8").CreateDataValidation().List("=Source!A1:A3");
        ws.Cell("A9").CreateDataValidation().WholeNumber.Between("=Source!A1", "=Other!A1");

        wb.Worksheet("Source").Delete();

        using var saved = SaveAndLoad(wb);
        foreach (var sheet in new[] { ws, saved.Worksheet("Target") })
        {
            Assert.AreEqual("#REF!=1", sheet.ConditionalFormats.Single().Values[1].Value);
            Assert.AreEqual("#REF!", sheet.Cell("A8").GetDataValidation().Value.TrimStart('='));
            Assert.AreEqual("#REF!", sheet.Cell("A9").GetDataValidation().MinValue.TrimStart('='));
            Assert.AreEqual("Other!A1", sheet.Cell("A9").GetDataValidation().MaxValue.TrimStart('='));
        }
    }

    [Test]
    [Issue("240")]
    public void Sparkline_has_no_source_after_the_delete_of_its_sheet()
    {
        using var wb = CreateWorkbook();
        var ws = wb.Worksheet("Target");
        ws.SparklineGroups.Add("A9", "Source!A1:C1").SetDateRange(wb.Worksheet("Source").Range("A2:C2"));
        ws.SparklineGroups.Add("A10", "Other!A1:C1").SetDateRange(wb.Worksheet("Other").Range("A2:C2"));

        wb.Worksheet("Source").Delete();

        AssertSparklines(ws);
        using var file = new MemoryStream();
        wb.SaveAs(file);
        using (var document = SpreadsheetDocument.Open(file, false))
        {
            var sparklines = document.WorkbookPart!.WorksheetParts.SelectMany(part => part.Worksheet!.Descendants<X14.Sparkline>()).ToList();
            Assert.AreEqual(new[] { ("A9", null), ("A10", "Other!A1:C1") }, sparklines.Select(s => (s.ReferenceSequence!.Text, s.Formula?.Text)));
        }

        using var saved = new XLWorkbook(file);
        AssertSparklines(saved.Worksheet("Target"));

        static void AssertSparklines(IXLWorksheet sheet)
        {
            var groups = sheet.SparklineGroups.ToList();
            Assert.IsNull(groups[0].Single().SourceData);
            Assert.IsNull(groups[0].DateRange);
            Assert.AreEqual("Other!A1:C1", groups[1].Single().SourceData!.RangeAddress.ToString(XLReferenceStyle.A1, true));
            Assert.AreEqual("Other!A2:C2", groups[1].DateRange!.RangeAddress.ToString(XLReferenceStyle.A1, true));
        }
    }

    [Test]
    [Issue("240")]
    public void Hidden_total_has_an_error_after_the_delete_of_its_sheet()
    {
        using var wb = CreateWorkbook();
        var ws = wb.Worksheet("Target");
        ws.Cell("E1").InsertData(new object[] { "Name", 1 });
        var table = ws.Range("E1:E2").CreateTable("T");
        table.ShowTotalsRow = true;
        table.Field(0).TotalsRowFormulaA1 = "Source!A1+Other!A1";
        table.ShowTotalsRow = false;

        wb.Worksheet("Source").Delete();
        table.ShowTotalsRow = true;

        Assert.AreEqual("#REF!+Other!A1", table.Field(0).TotalsRowFormulaA1);
    }

    [Test]
    [Issue("240")]
    public void Hidden_total_with_a_reference_to_the_totals_row_of_the_deleted_sheet_has_an_error()
    {
        using var wb = CreateWorkbook();
        var ws = wb.Worksheet("Source");
        ws.Cell("E1").InsertData(new object[] { "Name", 1 });
        var table = ws.Range("E1:E2").CreateTable("T");
        table.ShowTotalsRow = true;
        table.Field(0).TotalsRowFormulaA1 = "SUM(Source!E1:E3)";
        table.ShowTotalsRow = false;
        var copy = ws.CopyTo("Copy").Tables.Single();

        ws.Delete();
        copy.ShowTotalsRow = true;

        Assert.AreEqual("SUM(#REF!)", copy.Field(0).TotalsRowFormulaA1);
    }

    [TestCase(XLCFContentType.Number)]
    [TestCase(XLCFContentType.Percent)]
    [TestCase(XLCFContentType.Percentile)]
    [TestCase(XLCFContentType.Formula)]
    [Issue("240")]
    public void Threshold_with_a_reference_follows_the_cells(XLCFContentType type)
    {
        using var wb = CreateWorkbook();
        wb.Worksheet("Target").Range("A1:A5").AddConditionalFormat().ColorScale()
            .Minimum(type, "Source!$A$1", XLColor.Red)
            .Maximum(type, "10.5", XLColor.Green);
        using var loaded = SaveAndLoad(wb);

        foreach (var workbook in new[] { wb, loaded })
        {
            var values = workbook.Worksheet("Target").ConditionalFormats.Single().Values;
            workbook.Worksheet("Source").Row(1).InsertRowsAbove(1);
            Assert.AreEqual(("Source!$A$2", "10.5"), (values[1].Value, values[2].Value));
            Assert.AreEqual((true, type == XLCFContentType.Formula), (values[1].IsFormula, values[2].IsFormula));

            workbook.Worksheet("Source").Delete();
            Assert.AreEqual(("#REF!", "10.5"), (values[1].Value, values[2].Value));
        }
    }

    [Test]
    [Issue("240")]
    public void Threshold_that_is_not_a_valid_formula_does_not_change()
    {
        using var wb = CreateWorkbook();
        var ws = wb.Worksheet("Target");
        ws.Range("A1:A5").AddConditionalFormat().ColorScale()
            .Minimum(XLCFContentType.Number, "1.5.2", XLColor.Red)
            .Maximum(XLCFContentType.Maximum, "", XLColor.Green);

        ws.Range("A1:A5").CopyTo(ws.Cell("H1"));
        ws.Row(1).InsertRowsAbove(1);
        wb.Worksheet("Source").Delete();

        using var saved = SaveAndLoad(wb);
        Assert.IsTrue(saved.Worksheet("Target").ConditionalFormats.All(format => format.Values[1].Value == "1.5.2"));
    }

    /// <summary>
    /// Creates a workbook with the sheets <c>Source</c>, <c>Source2</c>, <c>Other</c> and <c>Target</c>.
    /// </summary>
    private static XLWorkbook CreateWorkbook()
    {
        var wb = new XLWorkbook();
        foreach (var name in new[] { "Source", "Source2", "Other", "Target" })
            wb.AddWorksheet(name).Cell("A1").InsertData(new[] { (1, 2, 3), (4, 5, 6), (7, 8, 9) });

        wb.Worksheet("Source").DefinedNames.Add("Local", "Source!$A$1");
        return wb;
    }

    /// <summary>
    /// Create a workbook with sheets that have their position in A1, and with the sheet <c>Target</c>.
    /// </summary>
    private static XLWorkbook CreateWorkbookWithSheets(params string[] names)
    {
        var wb = new XLWorkbook();
        foreach (var name in names)
        {
            var ws = wb.AddWorksheet(name);
            ws.Cell("A1").Value = ws.Position;
        }

        wb.AddWorksheet("Target");
        return wb;
    }

    private static void CreateTable(IXLWorksheet ws, string name)
    {
        ws.Cell("E1").InsertData(new[] { ("A", "B"), ("1", "2") });
        ws.Range("E1:F2").CreateTable(name).ShowTotalsRow = true;
    }

    private static XLWorkbook SaveAndLoad(XLWorkbook wb)
    {
        var file = new MemoryStream();
        wb.SaveAs(file);
        return new XLWorkbook(file);
    }
}
