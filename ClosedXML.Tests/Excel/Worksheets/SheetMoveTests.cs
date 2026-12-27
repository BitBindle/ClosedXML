using System.IO;
using System.Linq;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.Worksheets;

/// <summary>
/// The scenarios <c>ref3d-*</c>, <c>cross-sheet</c> and <c>sheet-names</c> of the repository DnaCalc/DnaCalc have the recorded results
/// of Excel for Windows.
/// </summary>
[TestFixture]
public class SheetMoveTests
{
    // Recorded results.
    [TestCase("SUM(Bb:Dd!A1)", "Dd", 3, "SUM(Bb:Cc!A1)", 110d)]
    [TestCase("SUM(Bb:Dd!A1)", "Bb", 5, "SUM(Cc:Dd!A1)", 1100d)]
    [TestCase("SUM(Bb:Cc!A1)", "Cc", 3, "SUM(Bb!A1)", 10d)]
    [TestCase("SUM(Bb:Dd!A1)", "Dd", 6, "SUM(Bb:Dd!A1)", 11110d)]
    [TestCase("SUM(Bb:Dd!A1)", "Dd", 4, "SUM(Bb:Dd!A1)", 1010d)]
    [TestCase("SUM(Bb:Dd!A1)", "Bb", 2, "SUM(Bb:Dd!A1)", 1111d)]
    [TestCase("SUM(Bb:Dd!A1)", "Bb", 4, "SUM(Bb:Dd!A1)", 1010d)]
    [TestCase("SUM(Bb:Dd!A1)", "Cc", 6, "SUM(Bb:Dd!A1)", 1010d)]
    [TestCase("SUM(Bb:Dd!A1)", "Ee", 4, "SUM(Bb:Dd!A1)", 11110d)] // The recording has a different value in Ee
    // The results of the other cases are not recorded. They follow the same rule.
    [TestCase("SUM(Bb:Dd!A1)", "Dd", 1, "SUM(Bb:Cc!A1)", 110d)]
    [TestCase("SUM(Bb:Dd!A1)", "Bb", 6, "SUM(Cc:Dd!A1)", 1100d)]
    [TestCase("SUM(Dd:Bb!A1)", "Dd", 3, "SUM(Cc:Bb!A1)", 110d)]
    [TestCase("SUM(Dd:Bb!A1)", "Bb", 5, "SUM(Dd:Cc!A1)", 1100d)]
    [TestCase("SUM(Bb:Bb!A1)", "Bb", 5, "SUM(Bb:Bb!A1)", 10d)]
    [TestCase("SUM(bb:dd!A1)+Dd!A1", "Dd", 3, "SUM(bb:Cc!A1)+Dd!A1", 1110d)]
    [TestCase("LEN(\"Bb:Dd!A1\")", "Dd", 3, "LEN(\"Bb:Dd!A1\")", 8d)]
    public void Range_of_sheets_loses_an_end_that_moves_to_the_other_side(string formula, string sheet, int position, string expected, double value)
    {
        using var wb = CreateWorkbook();
        var cell = wb.Worksheet("Main").Cell("A1");
        cell.FormulaA1 = formula;

        wb.Worksheet(sheet).Position = position;

        Assert.AreEqual(expected, cell.FormulaA1);
        Assert.AreEqual(value, cell.Value);
    }

    [Test]
    public void Range_of_sheets_does_not_get_a_lost_end_again()
    {
        using var wb = CreateWorkbook();
        var cell = wb.Worksheet("Main").Cell("A1");
        cell.FormulaA1 = "SUM(Bb:Dd!A1)";

        wb.Worksheet("Dd").Position = 3;
        wb.Worksheet("Dd").Position = 5;

        Assert.AreEqual("SUM(Bb:Cc!A1)", cell.FormulaA1);
        Assert.AreEqual(110, cell.Value);
    }

    [TestCase("SUM(Bb:'Dd'!A1)", "Dd", 3, "SUM(Bb:Cc!A1)")]
    [TestCase("SUM(Bb : Dd!A1)", "Dd", 3, "SUM(Bb:Cc!A1)")]
    [TestCase("SUM(Bb : Dd!A1)", "Bb", 5, "SUM(Cc:Dd!A1)")]
    [TestCase("SUM(Bb:'My data'!A1)", "My data", 3, "SUM(Bb:Dd!A1)")]
    [TestCase("SUM('Bb:My data'!A1)", "My data", 3, "SUM(Bb:Dd!A1)")]
    public void Each_form_of_a_range_of_sheets_loses_an_end(string formula, string sheet, int position, string expected)
    {
        using var wb = CreateWorkbook();
        wb.Worksheet("Ee").Name = "My data";
        var cell = wb.Worksheet("Main").Cell("A1");
        cell.FormulaA1 = formula;
        var name = wb.DefinedNames.Add("Total", formula);

        wb.Worksheet(sheet).Position = position;

        Assert.AreEqual(expected, cell.FormulaA1);
        Assert.AreEqual(expected, name.RefersTo);
    }

    [Test]
    public void New_position_of_a_deleted_sheet_does_not_change_the_workbook()
    {
        using var wb = CreateWorkbook();
        var sheet = wb.Worksheet("Dd");
        sheet.Delete();
        wb.AddWorksheet("Dd");
        var cell = wb.Worksheet("Main").Cell("A1");
        cell.FormulaA1 = "SUM(Bb:Dd!A1)";

        sheet.Position = 1;

        Assert.AreEqual("SUM(Bb:Dd!A1)", cell.FormulaA1);
        Assert.AreEqual(new[] { "Main", "Aa", "Bb", "Cc", "Ee", "Dd" }, wb.Worksheets.OrderBy(ws => ws.Position).Select(ws => ws.Name));
        Assert.AreEqual(1, wb.Worksheet("Main").Position);
    }

    [Test]
    public void Name_with_an_apostrophe_can_be_the_new_end()
    {
        using var wb = CreateWorkbook();
        wb.Worksheet("Bb").Name = "My Sheet";
        wb.Worksheet("Cc").Name = "O'Brien";
        wb.Worksheet("Dd").Name = "It's 2024";
        var cell = wb.Worksheet("Main").Cell("A1");
        cell.FormulaA1 = "SUM('My Sheet:It''s 2024'!A1)";

        wb.Worksheet("It's 2024").Position = 2;

        Assert.AreEqual("SUM('My Sheet:O''Brien'!A1)", cell.FormulaA1);
    }

    [Test]
    public void Range_of_sheets_without_a_second_worksheet_is_an_error()
    {
        using var wb = new XLWorkbook();
        wb.AddWorksheet("First");
        wb.WorksheetsInternal.AddUnsupported(new XLWorkbook.UnsupportedSheet(wb, "Chart") { SheetId = 9, Position = 2 });
        wb.AddWorksheet("Last", 3);
        var cell = wb.AddWorksheet("Target", 4).Cell("B1");
        cell.FormulaA1 = "SUM(First:Chart!A1)";

        wb.Worksheet("First").Position = 3;

        Assert.AreEqual("SUM(#REF!)", cell.FormulaA1);
    }

    [Test]
    public void Positions_with_a_gap_do_not_change_the_rule()
    {
        // The position after the last sheet makes a gap.
        using var wb = CreateWorkbook();
        var main = wb.Worksheet("Main");
        main.Cell("A1").FormulaA1 = "SUM(Bb:Ee!A1)";
        main.Cell("A2").FormulaA1 = "SUM(Aa:Bb!A1)";
        wb.Worksheet("Ee").Position = 7;

        wb.Worksheet("Bb").Position = 6;
        Assert.AreEqual("SUM(Bb:Ee!A1)", main.Cell("A1").FormulaA1);
        Assert.AreEqual(10010, main.Cell("A1").Value);
        Assert.AreEqual("SUM(Aa:Bb!A1)", main.Cell("A2").FormulaA1);
        Assert.AreEqual(1111, main.Cell("A2").Value);

        wb.Worksheet("Bb").Position = 7;
        Assert.AreEqual("SUM(Ee!A1)", main.Cell("A1").FormulaA1);
        Assert.AreEqual("SUM(Aa:Bb!A1)", main.Cell("A2").FormulaA1);
    }

    [Test]
    public void New_sheet_with_a_high_position_does_not_change_the_rule()
    {
        using var wb = CreateWorkbook();
        wb.AddWorksheet("Far", 20).Cell("A1").Value = 5;
        wb.AddWorksheet("Farther", 30).Cell("A1").Value = 7;
        var cell = wb.Worksheet("Main").Cell("A1");
        cell.FormulaA1 = "SUM(Far:Farther!A1)";

        wb.Worksheet("Far").Position = 9;
        Assert.AreEqual("SUM(Far:Farther!A1)", cell.FormulaA1);

        wb.Worksheet("Farther").Position = 8;
        Assert.AreEqual("SUM(Far!A1)", cell.FormulaA1);
    }

    [Test]
    public void Reference_to_a_missing_sheet_does_not_change()
    {
        using var wb = CreateWorkbook();
        var cell = wb.Worksheet("Main").Cell("A1");
        cell.FormulaA1 = "SUM(Bb:Missing!A1)";

        wb.Worksheet("Bb").Position = 5;

        Assert.AreEqual("SUM(Bb:Missing!A1)", cell.FormulaA1);
    }

    [Test]
    public void Same_position_does_not_change_a_formula()
    {
        using var wb = CreateWorkbook();
        var cell = wb.Worksheet("Main").Cell("A1");
        cell.FormulaA1 = "SUM(Bb:Dd!A1)";
        Assert.AreEqual(1110, cell.Value);

        wb.Worksheet("Dd").Position = 5;

        Assert.AreEqual("SUM(Bb:Dd!A1)", cell.FormulaA1);
        Assert.IsFalse(cell.NeedsRecalculation);
    }

    [Test]
    public void Each_formula_of_the_workbook_changes()
    {
        const string formula = "SUM(Bb:Dd!$A$1)";
        const string expected = "SUM(Bb:Cc!$A$1)";
        using var wb = CreateWorkbook();
        var ws = wb.Worksheet("Main");
        ws.Range("B1:B2").FormulaArrayA1 = formula;
        wb.DefinedNames.Add("Range", "Bb:Dd!$A$1");
        ws.DefinedNames.Add("Local", formula);
        ws.Range("C1:C2").AddConditionalFormat().WhenIsTrue(formula).Fill.SetBackgroundColor(XLColor.Red);
        ws.Cell("C3").CreateDataValidation().Custom(formula);
        ws.SparklineGroups.Add("C4", "Dd!A1:C1");
        ws.Cell("E1").InsertData(new object[] { "Name", 1 });
        var table = ws.Range("E1:E2").CreateTable("T");
        table.ShowTotalsRow = true;
        table.Field(0).TotalsRowFormulaA1 = formula;
        table.ShowTotalsRow = false;

        wb.Worksheet("Dd").Position = 2;

        table.ShowTotalsRow = true;
        Assert.AreEqual(expected, table.Field(0).TotalsRowFormulaA1);
        using var file = new MemoryStream();
        wb.SaveAs(file);
        using var saved = new XLWorkbook(file);
        foreach (var workbook in new[] { wb, saved })
        {
            var sheet = workbook.Worksheet("Main");
            Assert.AreEqual(expected, sheet.Cell("B2").FormulaA1);
            Assert.AreEqual("Bb:Cc!$A$1", workbook.DefinedName("Range")!.RefersTo);
            Assert.AreEqual(expected, sheet.DefinedName("Local").RefersTo);
            Assert.AreEqual(expected, sheet.ConditionalFormats.Single().Values[1].Value);
            Assert.AreEqual(expected, sheet.Cell("C3").GetDataValidation().Value.TrimStart('='));
            Assert.AreEqual("Dd!A1:C1", sheet.SparklineGroups.Single().Single().SourceData!.RangeAddress.ToString(XLReferenceStyle.A1, true));
        }
    }

    /// <summary>
    /// The cell A1 of each sheet after the first one is a power of 10.
    /// </summary>
    private static XLWorkbook CreateWorkbook()
    {
        var wb = new XLWorkbook();
        wb.AddWorksheet("Main");
        var number = 1;
        foreach (var name in new[] { "Aa", "Bb", "Cc", "Dd", "Ee" })
        {
            wb.AddWorksheet(name).Cell("A1").Value = number;
            number *= 10;
        }

        return wb;
    }
}
