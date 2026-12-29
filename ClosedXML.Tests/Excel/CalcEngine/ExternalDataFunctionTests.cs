using System.IO;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

[TestFixture]
public class ExternalDataFunctionTests
{
    // A check workbook has these results of Excel. The workbook has no connection, and the computer does not have the program.
    [TestCase("CUBEVALUE(\"conn\",\"x\")")]
    [TestCase("CUBEMEMBER(\"conn\",\"x\")")]
    [TestCase("CUBESET(\"conn\",\"x\")")]
    [TestCase("CUBESETCOUNT(\"x\")")]
    [TestCase("CUBESETCOUNT(CUBESET(\"conn\",\"x\"))")]
    [TestCase("CUBEMEMBERPROPERTY(\"conn\",\"x\",\"y\")")]
    [TestCase("CUBERANKEDMEMBER(\"conn\",\"x\",1)")]
    [TestCase("CUBEKPIMEMBER(\"conn\",\"x\",1)")]
    [TestCase("CUBEVALUE(\"\",\"x\")")]
    [TestCase("CUBEVALUE(1,\"x\")")]
    [TestCase("RTD(\"a.b\",,\"b\")")]
    [TestCase("RTD(\"a.b\",\"\",\"b\")")]
    [TestCase("RTD(\"\",,\"b\")")]
    [Issue("338")]
    public void Function_without_a_data_source_is_not_available(string formula)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").FormulaA1 = formula;
        ws.Cell("A2").SetDynamicFormulaA1(formula);
        Assert.AreEqual(XLError.NoValueAvailable, ws.Cell("A1").Value);
        Assert.AreEqual(XLError.NoValueAvailable, ws.Cell("A2").Value);
        Assert.AreEqual(XLError.NoValueAvailable, XLWorkbook.EvaluateExpr(formula));
    }

    // The result is not recorded. Most functions have this rule.
    [TestCase("CUBEVALUE(\"conn\",#REF!)", XLError.CellReference)]
    [TestCase("RTD(\"a.b\",,A1)", XLError.DivisionByZero)]
    [TestCase("CUBEVALUE(\"conn\",A1:A2)", XLError.NoValueAvailable)] // The functions do not read the items of a range or an array.
    [TestCase("CUBESETCOUNT({#REF!,1})", XLError.NoValueAvailable)]
    [Issue("338")]
    public void Error_in_an_argument_is_the_result(string formula, XLError expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").FormulaA1 = "1/0";
        ws.Cell("B1").FormulaA1 = formula;
        Assert.AreEqual(expected, ws.Cell("B1").Value);
    }

    [Test]
    [Issue("338")]
    public void Load_keeps_the_result_of_the_file()
    {
        using var stream = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            wb.AddWorksheet().Cell("A1").FormulaA1 = "CUBEVALUE(\"conn\",\"x\")";
            wb.SaveAs(stream, new SaveOptions { EvaluateFormulasBeforeSaving = true });
        }

        using var file = PackageEditor.Edit(stream, "xl/worksheets/sheet1.xml", xml => xml.Replace(" t=\"e\"", "").Replace("<x:v>#N/A</x:v>", "<x:v>12</x:v>").Replace("<v>#N/A</v>", "<v>12</v>"));
        using var loaded = new XLWorkbook(file);
        Assert.AreEqual(12, loaded.Worksheet(1).Cell("A1").Value);
        loaded.RecalculateAllFormulas();
        Assert.AreEqual(XLError.NoValueAvailable, loaded.Worksheet(1).Cell("A1").Value);
    }
}
