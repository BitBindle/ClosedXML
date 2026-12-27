using System.IO;
using System.Linq;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel;

/// <summary>
/// The scenarios <c>names</c> and <c>manual-names</c> of the repository DnaCalc/DnaCalc have recorded results of Excel. They have names
/// with the scope of the workbook in formulas of cells.
/// </summary>
[TestFixture]
public class DefinedNameRenameTests
{
    // The recorded formulas have the same form with different names, e.g. "K+1" and "Konst+1".
    [TestCase("Rate+1", "Percent+1", 3d)]
    [TestCase("SUM(Base)*Rate", "SUM(Base)*Percent", 12d)]
    [TestCase("IF(Base>3,Base,Rate)", "IF(Base>3,Base,Percent)", 6d)]
    // No result is recorded for the other formulas.
    [TestCase("RATE*2", "Percent*2", 4d)]
    [TestCase("Main!Rate", "Main!Percent", 2d)]
    [TestCase("Other!Rate", "Other!Rate", 100d)]
    [TestCase("RATE(2,-55,100)", "RATE(2,-55,100)", 0.065964600977871)]
    [TestCase("LEN(\"Rate\")+Rates", "LEN(\"Rate\")+Rates", 54d)]
    [TestCase("LET(Rate,5,Rate+1)", "LET(Rate,5,Rate+1)", 6d)]
    public void Formula_gets_the_new_name(string formula, string expected, double value)
    {
        using var wb = CreateWorkbook();
        var cell = wb.Worksheet("Main").Cell("C1");
        cell.FormulaA1 = formula;
        Assert.AreEqual(value, cell.Value.GetNumber(), 1E-9);

        wb.DefinedName("Rate")!.Name = "Percent";

        Assert.AreEqual(expected, cell.FormulaA1.Replace("_xlfn.", string.Empty).Replace("_xlpm.", string.Empty));
        Assert.AreEqual(value, cell.Value.GetNumber(), 1E-9);
    }

    [Test]
    public void Scope_of_the_name_decides_which_formulas_change()
    {
        using var wb = CreateWorkbook();
        foreach (var ws in wb.Worksheets)
        {
            ws.Cell("C1").FormulaA1 = "Rate";
            ws.Cell("C2").FormulaA1 = "Other!Rate";
            ws.Cell("C3").FormulaA1 = "Main!Rate";
        }

        wb.Worksheet("Other").DefinedName("Rate").Name = "Local";
        Assert.AreEqual(new[] { "Rate", "Other!Local", "Main!Rate" }, GetFormulas("Main"));
        Assert.AreEqual(new[] { "Local", "Other!Local", "Main!Rate" }, GetFormulas("Other"));

        wb.DefinedName("Rate")!.Name = "Percent";
        Assert.AreEqual(new[] { "Percent", "Other!Local", "Main!Percent" }, GetFormulas("Main"));
        Assert.AreEqual(new[] { "Local", "Other!Local", "Main!Percent" }, GetFormulas("Other"));
        Assert.AreEqual(new XLCellValue[] { 2, 100, 2 }, wb.Worksheet("Main").Cells("C1:C3").Select(cell => cell.Value));
        Assert.AreEqual(new XLCellValue[] { 100, 100, 2 }, wb.Worksheet("Other").Cells("C1:C3").Select(cell => cell.Value));

        string[] GetFormulas(string sheet) => wb.Worksheet(sheet).Cells("C1:C3").Select(cell => cell.FormulaA1).ToArray();
    }

    [Test]
    public void Call_of_a_lambda_gets_the_new_name()
    {
        using var wb = CreateWorkbook();
        var ws = wb.Worksheet("Main");
        wb.DefinedNames.Add("AddOne", "LAMBDA(x,x+1)");
        ws.DefinedNames.Add("AddTwo", "LAMBDA(x,AddOne(AddOne(x)))");
        ws.Cell("C1").FormulaA1 = "AddOne(1)";
        ws.Cell("C2").FormulaA1 = "Main!AddTwo(1)";

        wb.DefinedName("AddOne")!.Name = "Next";
        ws.DefinedName("AddTwo").Name = "PlusTwo";

        Assert.AreEqual("Next(1)", ws.Cell("C1").FormulaA1);
        Assert.AreEqual("Main!PlusTwo(1)", ws.Cell("C2").FormulaA1);
        StringAssert.EndsWith("Next(Next(_xlpm.x)))", ws.DefinedName("PlusTwo").RefersTo);
        Assert.AreEqual(2, ws.Cell("C1").Value);
        Assert.AreEqual(3, ws.Cell("C2").Value);
    }

    [Test]
    public void Name_with_the_prefix_of_the_workbook_gets_the_new_name()
    {
        using var wb = CreateWorkbook();
        var ws = wb.Worksheet("Main");
        wb.DefinedNames.Add("AddOne", "LAMBDA(x,x+1)");
        ws.Cell("C1").FormulaA1 = "[0]!AddOne(1)";
        ws.Cell("C2").FormulaA1 = "[0]!AddOne";
        ws.Cell("C3").FormulaA1 = "[1]!AddOne(1)+[1]!AddOne";

        wb.DefinedName("AddOne")!.Name = "Next";

        Assert.AreEqual("[0]!Next(1)", ws.Cell("C1").FormulaA1);
        Assert.AreEqual("[0]!Next", ws.Cell("C2").FormulaA1);
        Assert.AreEqual("[1]!AddOne(1)+[1]!AddOne", ws.Cell("C3").FormulaA1);
    }

    [Test]
    public void New_name_can_differ_only_in_the_case_of_its_letters()
    {
        using var wb = CreateWorkbook();
        var cell = wb.Worksheet("Main").Cell("C1");
        cell.FormulaA1 = "Rate+1";

        wb.DefinedName("Rate")!.Name = "rate";

        Assert.AreEqual("rate", wb.DefinedName("RATE")!.Name);
        Assert.AreEqual("rate+1", cell.FormulaA1);
        Assert.AreEqual(3, cell.Value);
    }

    [Test]
    public void Each_formula_of_the_workbook_changes()
    {
        using var wb = CreateWorkbook();
        var ws = wb.Worksheet("Main");
        wb.DefinedNames.Add("Twice", "Base*2");
        ws.Range("B1:B2").FormulaArrayA1 = "Base*1";
        ws.Range("C1:C2").AddConditionalFormat().WhenIsTrue("SUM(Base)>1").Fill.SetBackgroundColor(XLColor.Red);
        ws.Cell("C3").CreateDataValidation().List("=Base");
        ws.Cell("E1").InsertData(new object[] { "Name", 1 });
        var table = ws.Range("E1:E2").CreateTable("T");
        table.ShowTotalsRow = true;
        table.Field(0).TotalsRowFormulaA1 = "SUM(Base)";
        table.ShowTotalsRow = false;

        wb.DefinedName("Base")!.Name = "Start";

        table.ShowTotalsRow = true;
        Assert.AreEqual("SUM(Start)", table.Field(0).TotalsRowFormulaA1);
        using var file = new MemoryStream();
        wb.SaveAs(file);
        using var saved = new XLWorkbook(file);
        foreach (var workbook in new[] { wb, saved })
        {
            var sheet = workbook.Worksheet("Main");
            Assert.AreEqual("Start*1", sheet.Cell("B2").FormulaA1);
            Assert.AreEqual("Start*2", workbook.DefinedName("Twice")!.RefersTo);
            Assert.AreEqual("SUM(Start)>1", sheet.ConditionalFormats.Single().Values[1].Value);
            Assert.AreEqual("Start", sheet.Cell("C3").GetDataValidation().Value.TrimStart('='));
        }
    }

    [Test]
    public void Formula_that_already_has_the_new_name_gets_a_value()
    {
        using var wb = CreateWorkbook();
        var ws = wb.Worksheet("Main");
        ws.Cell("C1").FormulaA1 = "Percent+0";
        ws.Cell("C2").FormulaA1 = "FORMULATEXT(C3)";
        ws.Cell("C3").FormulaA1 = "Rate";
        Assert.AreEqual(XLError.NameNotRecognized, ws.Cell("C1").Value);
        Assert.AreEqual("=Rate", ws.Cell("C2").Value);

        wb.DefinedName("Rate")!.Name = "Percent";

        Assert.AreEqual(2, ws.Cell("C1").Value);
        Assert.AreEqual("=Percent", ws.Cell("C2").Value);
    }

    /// <summary>
    /// The result of Excel is not recorded.
    /// </summary>
    [Test]
    public void Formula_uses_the_name_of_its_sheet_if_the_sheet_already_has_the_new_name()
    {
        using var wb = CreateWorkbook();
        var ws = wb.AddWorksheet("Third");
        ws.DefinedNames.Add("Percent", "7");
        ws.Cell("A1").FormulaA1 = "Rate";
        Assert.AreEqual(2, ws.Cell("A1").Value);

        wb.DefinedName("Rate")!.Name = "Percent";

        Assert.AreEqual("Percent", ws.Cell("A1").FormulaA1);
        Assert.AreEqual(7, ws.Cell("A1").Value);
    }

    [Test]
    public void New_name_in_a_deleted_sheet_does_not_change_a_new_sheet_with_the_same_name()
    {
        using var wb = CreateWorkbook();
        var name = wb.Worksheet("Other").DefinedName("Rate");
        wb.Worksheet("Other").Delete();
        var ws = wb.AddWorksheet("Other");
        ws.DefinedNames.Add("Rate", "3");
        ws.Cell("A1").FormulaA1 = "Rate";

        name.Name = "Percent";

        Assert.AreEqual("Rate", ws.Cell("A1").FormulaA1);
        Assert.AreEqual(3, ws.Cell("A1").Value);
    }

    [Test]
    public void Name_of_a_chart_sheet_hides_the_name_of_the_workbook()
    {
        using var wb = CreateWorkbook();
        var chart = new XLWorkbook.UnsupportedSheet(wb, "Chart") { SheetId = 9, Position = 3 };
        chart.DefinedNames.Add("Rate", "9");
        chart.DefinedNames.Add("Twice", "Rate*2");
        chart.DefinedNames.Add("More", "Base+1");
        wb.WorksheetsInternal.AddUnsupported(chart);
        var cell = wb.Worksheet("Main").Cell("C1");
        cell.FormulaA1 = "Chart!Rate+Rate";

        wb.DefinedName("Rate")!.Name = "Percent";
        wb.DefinedName("Base")!.Name = "Start";

        Assert.AreEqual("Chart!Rate+Percent", cell.FormulaA1);
        Assert.AreEqual("Rate*2", chart.DefinedNames.DefinedName("Twice").RefersTo);
        Assert.AreEqual("Start+1", chart.DefinedNames.DefinedName("More").RefersTo);
    }

    [Test]
    public void New_name_of_a_deleted_name_does_not_change_a_formula()
    {
        using var wb = CreateWorkbook();
        var cell = wb.Worksheet("Main").Cell("C1");
        cell.FormulaA1 = "Rate";
        var name = wb.DefinedName("Rate")!;
        name.Delete();

        name.Name = "Percent";

        Assert.AreEqual("Rate", cell.FormulaA1);
    }

    private static XLWorkbook CreateWorkbook()
    {
        var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Main");
        ws.Cell("A1").Value = 2;
        ws.Cell("A2").Value = 6;
        wb.DefinedNames.Add("Rate", "Main!$A$1");
        wb.DefinedNames.Add("Base", "Main!$A$2");
        wb.DefinedNames.Add("Rates", "50");
        var other = wb.AddWorksheet("Other");
        other.Cell("A1").Value = 100;
        other.DefinedNames.Add("Rate", "Other!$A$1");
        return wb;
    }
}
