using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

/// <summary>
/// Excel for Windows rounds the result of an operation two times, at first to 64 bits and then to 53 bits. A calculation with one
/// rounding gives different last digits.
/// </summary>
[TestFixture]
[Issue("339")]
public class ArithmeticStepTests
{
    /// <summary>
    /// Recorded results of Excel for Windows in the repository DnaCalc/dnacalc.
    /// </summary>
    [TestCase("0.00995*8786.7", 87.42766500000002)]
    [TestCase("0.0989043*6004.60993", 593.8817418996989)]
    [TestCase("8770*39.49", 346327.30000000005)]
    [TestCase("3.988*6910", 27557.08)]
    [TestCase("0.7946906/6.753798", 0.11766573415432324)]
    [TestCase("2872/92.666", 30.993028726825372)]
    [TestCase("7410/0.876412", 8454.927591132939)]
    [TestCase("660+0.0000820954603", 660.0000820954604)]
    [TestCase("486+0.0000744118", 486.00007441180003)]
    [TestCase("0.620119+0.0000007172", 0.6201197171999999)]
    [TestCase("0.8632564-0.000000791", 0.8632556090000001)]
    [TestCase("18.598979-0.0000184993365", 18.5989605006635)]
    [TestCase("422-0.000005539", 421.99999446100003)]
    [TestCase("SUM(660,0.0000820954603)", 660.0000820954604)]
    [TestCase("SUM(486,0.0000744118)", 486.00007441180003)]
    [TestCase("PRODUCT(0.00995,8786.7)", 87.42766500000002)]
    [TestCase("PRODUCT(9253,0.0040043)", 37.051787899999994)]
    [TestCase("AVERAGE(0.00929484101,56.9624373,0.000132739)", 18.99062162667)]
    [TestCase("AVERAGE(612.90519,3.63553,0.0000000004556)", 205.5135733334852)]
    [TestCase("SUMSQ(7782.3,1427)", 62600522.29000001)]
    [TestCase("SUMSQ(3.8535,0.0071734787)", 14.84951370879666)]
    [TestCase("SUMSQ(0.0025426,96.2)", 9254.440006464814)]
    [TestCase("SUM(1.7762988,90.76,0.06909353,98.6,0.084976224)*1.48+0.2642326", 283.37397805992)]
    [TestCase("SUM(0.0541,916.463,1.855231,0.0430320825,0.14960241)*8.5+0.6264274", 7808.428634086248)]
    [TestCase("CONFIDENCE(0.05,2.5,50)", 0.6929519121748386)]
    [TestCase("CONFIDENCE.NORM(0.05,1,4)", 0.9799819922700268)]
    public void Result_has_the_last_digits_of_Excel(string formula, double expected)
    {
        Assert.AreEqual(expected, XLWorkbook.EvaluateExpr(formula));
    }

    /// <summary>
    /// The expected values are the exact results, rounded to 64 bits and then to 53 bits after each operation.
    /// </summary>
    [TestCase("AVERAGEA(612.90519,3.63553,0.0000000004556)", 205.5135733334852)]
    [TestCase("SUMPRODUCT(0.00995,8786.7)", 87.42766500000002)]
    [TestCase("SUMPRODUCT({660,0.0000820954603})", 660.0000820954604)]
    [TestCase("SUMX2MY2(9291.4733,9137.13)", 2844331.4477128983)]
    [TestCase("SUMX2MY2(3618.819,4828.07)", -10214408.970138995)]
    [TestCase("SUMX2PY2(8264.1044,7023.087)", 117619172.54366837)]
    [TestCase("SUMX2PY2(3619.76443,4097.53086)", 29892453.677345563)]
    [TestCase("SUMXMY2(3920.93186,4021.58948)", 10131.95646406439)]
    [TestCase("SUMXMY2(2814.82,4828.12457)", 4053395.2915828843)]
    public void Function_rounds_the_result_of_each_operation_two_times(string formula, double expected)
    {
        Assert.AreEqual(expected, XLWorkbook.EvaluateExpr(formula));
    }

    [TestCase("SUM(A1:A2)", 660.0000820954604)]
    [TestCase("SUMIF(A1:A2,\">0\")", 660.0000820954604)]
    [TestCase("SUBTOTAL(9,A1:A2)", 660.0000820954604)]
    [TestCase("DSUM(B1:C3,2,D1:D2)", 660.0000820954604)]
    [TestCase("AVERAGEIF(A1:A2,\">0\")", 330.0000410477302)]
    [TestCase("DAVERAGE(B1:C3,2,D1:D2)", 330.0000410477302)]
    [TestCase("DPRODUCT(E1:F3,2,D1:D2)", 87.42766500000002)]
    public void Function_with_cells_uses_the_same_operations(string formula, double expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new[] { 660, 0.0000820954603 });
        ws.Cell("B1").InsertData(new object[] { ("Key", "Value"), ("a", 660), ("a", 0.0000820954603) });
        ws.Cell("D1").InsertData(new[] { "Key", "a" });
        ws.Cell("E1").InsertData(new object[] { ("Key", "Value"), ("a", 0.00995), ("a", 8786.7) });
        Assert.AreEqual(expected, ws.Evaluate(formula));
    }

    /// <summary>
    /// Recorded results of Excel for Windows in the repository DnaCalc/dnacalc. The arguments have more digits than a number in a
    /// formula can have.
    /// </summary>
    [TestCase(83.51817816688116, -6.9027161062857425E-15)]
    [TestCase(83.51817816689172, -6.902716106280361E-15)]
    public void SeriesSum_has_the_last_digits_of_Excel(double x, double expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new[] { x, -10.893287012042872, 1.75282722283084 });
        ws.Cell("B1").InsertData(new[] { -0.16458325753564515, 1741.364562455876, -1.832821423871763 });
        Assert.AreEqual(expected, ws.Evaluate("SERIESSUM(A1,A2,A3,B1:B3)"));
    }

    /// <summary>
    /// The quotient is a little less than 3, and the two roundings give 3. The result of Excel is not recorded.
    /// </summary>
    [Test]
    public void Quotient_uses_the_steps_of_a_division()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new[] { 13510798882111484, 4503599627370495 });
        Assert.AreEqual(3, ws.Evaluate("A1/A2"));
        Assert.AreEqual(3, ws.Evaluate("QUOTIENT(A1,A2)"));
    }

    [TestCase(0)]
    [TestCase(5)]
    public void Quotient_has_no_result_for_a_divisor_below_the_smallest_normal_number(double dividend)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new[] { dividend, 1E-310 });
        Assert.AreEqual(XLError.NumberInvalid, ws.Evaluate("QUOTIENT(A1,A2)"));
    }

    [Test]
    public void SeriesSum_has_no_result_for_a_sum_that_is_too_large()
    {
        Assert.AreEqual(XLError.NumberInvalid, XLWorkbook.EvaluateExpr("SERIESSUM(1,0,1,{9E+307,9E+307})"));
    }

    [TestCase("SERIESSUM(-8,1/3,1,{1,2})", 0)]
    [TestCase("SERIESSUM(-2,0.5,0.5,{1,3})", -6)]
    [TestCase("SERIESSUM(0,1,1,{1,2})", 0)]
    public void SeriesSum_ignores_the_root_of_a_negative_number(string formula, double expected)
    {
        Assert.AreEqual(expected, XLWorkbook.EvaluateExpr(formula));
    }

    /// <summary>
    /// Recorded results of Excel for Windows in the repository DnaCalc/dnacalc.
    /// </summary>
    [TestCase(-0.1, -1.7969313486231571E+308)]
    [TestCase(-0.1, double.MinValue)]
    [TestCase(-0.2, double.MinValue)]
    public void SeriesSum_has_no_result_for_an_infinite_exponent(double initial, double step)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new[] { 1.9999999999999996, initial, step });
        ws.Cell("B1").InsertData(new[] { -100, 360, 5E+101, double.MaxValue, 9007199254740992, 1 });
        Assert.AreEqual(XLError.NumberInvalid, ws.Evaluate("SERIESSUM(A1,A2,A3,B1:B6)"));
    }

    [Test]
    public void SeriesSum_skips_a_blank_coefficient()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("B1").Value = 5;
        ws.Cell("B3").Value = 7;
        Assert.AreEqual(19, ws.Evaluate("SERIESSUM(2,0,1,B1:B3)"));

        // Not recorded
        Assert.AreEqual(0, ws.Evaluate("SERIESSUM(2,0,1,C1:C3)"));
        Assert.AreEqual(0, ws.Evaluate("SERIESSUM(2,0,1,C1)"));
    }

    [Test]
    public void Divisor_with_less_than_53_bits_is_zero()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new[] { 1E-300, 1E-310, 2.2250738585072014E-308 });
        Assert.AreEqual(XLError.DivisionByZero, ws.Evaluate("A1/A2"));
        Assert.AreEqual(XLError.DivisionByZero, ws.Evaluate("A2/A2"));
        Assert.AreEqual(1, ws.Evaluate("A3/A3"));
    }

    [TestCase("CONFIDENCE(1E-16,1,5)")]
    [TestCase("CONFIDENCE.NORM(1E-20,1,5)")]
    public void Confidence_has_no_result_for_a_very_small_alpha(string formula)
    {
        Assert.AreEqual(XLError.NumberInvalid, XLWorkbook.EvaluateExpr(formula));
    }
}
