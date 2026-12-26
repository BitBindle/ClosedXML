using System.IO;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

[TestFixture]
[SetCulture("en-US")]
public class FormulaConstantTests
{
    /// <remarks>The expected results are the recorded results of Excel in the repository <c>DnaCalc/DnaCalc</c>.</remarks>
    [TestCase("134217727.99999999", 134217727.999999)]
    [TestCase("3.2999999999999998", 3.29999999999999)]
    [TestCase("0.0032999999999999998", 0.00329999999999999)]
    [TestCase(".32999999999999998", 0.329999999999999)]
    [TestCase("3.2999999999999998E-20", 3.29999999999999E-20)]
    [TestCase("1234567890123456789", 1234567890123450000)]
    [TestCase("100000000000000000000", 1E20)] // Only zeros are after the first digits.
    [TestCase("123456789012.345", 123456789012.345)]
    [TestCase("INDEX({1.2999999999999998,1},1,1)", 1.29999999999999)]
    [TestCase("INDEX({-1.2999999999999998,1},1,1)", -1.29999999999999)]
    [TestCase("INDEX({ - 1.2999999999999998 ,1},1,1)", -1.29999999999999)]
    [TestCase("-1.2999999999999998", -1.29999999999999)]
    [Issue("371")]
    public void Number_has_first_15_digits_of_formula(string formula, double expected)
    {
        Assert.AreEqual(expected, XLWorkbook.EvaluateExpr(formula));
    }

    [Test]
    [Issue("371")]
    public void Number_can_have_many_digits()
    {
        var digits = new string('3', 200);

        Assert.AreEqual(0.333333333333333, XLWorkbook.EvaluateExpr("0." + digits));
        Assert.AreEqual(0.333333333333333, XLWorkbook.EvaluateExpr($"IMREAL(\"0.{digits}\")"));
    }

    [Test]
    [Issue("371")]
    public void Number_of_cell_has_all_digits()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = 3.3000000000000003;
        ws.Cell("A2").FormulaA1 = "A1";

        Assert.AreEqual(3.3000000000000003, ws.Cell("A2").Value);
    }

    [TestCase("IMREAL(\"1.234567890123456789+0i\")", 1.23456789012345)]
    [TestCase("IMAGINARY(\"-9.99999999999999999i\")", -9.99999999999999)]
    [TestCase("IMAGINARY(\"12345678901234567890i\")", 1.23456789012345E19)]
    [TestCase("IMREAL(\"-1.234567890123456789e-200\")", -1.23456789012345E-200)]
    [Issue("371")]
    public void Complex_number_has_first_15_digits_of_text(string formula, double expected)
    {
        Assert.AreEqual(expected, XLWorkbook.EvaluateExpr(formula));
    }

    [Test]
    [SetCulture("de-DE")]
    [Issue("371")]
    public void Complex_number_with_decimal_comma_has_first_15_digits_of_text()
    {
        using var wb = new XLWorkbook();
        Assert.AreEqual(1.23456789012345, wb.Evaluate("IMREAL(\"1,234567890123456789+0i\")"));
    }

    /// <remarks>The expected results are the recorded results of Excel in the repository <c>DnaCalc/DnaCalc</c>.</remarks>
    [TestCase("IFERROR(#GETTING_DATA,1)", 1)]
    [TestCase("ISERR(#GETTING_DATA)", true)]
    [TestCase("IFNA(#GETTING_DATA,1)", XLError.GettingData)]
    [TestCase("#getting_data+1", XLError.GettingData)]
    [Issue("371")]
    public void Formula_can_contain_error_of_external_data(string formula, object expected)
    {
        Assert.AreEqual(XLCellValue.FromObject(expected), XLWorkbook.EvaluateExpr(formula));
    }

    [Test]
    [Issue("371")]
    public void File_can_contain_error_of_external_data()
    {
        using var stream = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet();
            ws.Cell("A1").Value = XLError.GettingData;
            ws.Cell("A2").FormulaA1 = "A1";
            wb.SaveAs(stream, new SaveOptions { EvaluateFormulasBeforeSaving = true });
        }

        using var loaded = new XLWorkbook(stream);
        var sheet = loaded.Worksheets.Worksheet(1);
        Assert.AreEqual(XLError.GettingData, sheet.Cell("A1").Value);
        Assert.AreEqual(XLError.GettingData, sheet.Cell("A2").CachedValue);
    }
}
