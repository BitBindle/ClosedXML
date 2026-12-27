using System.Globalization;
using System.Linq;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

/// <summary>
/// Tests of the last digits of the regression functions and of variables that are nearly dependent. The expected values are
/// results of Excel.
/// </summary>
[TestFixture]
[Issue("381")]
public class RegressionResultTests
{
    [TestCase("LINEST({1;2;4;7},{1,2;2,4;5,10;4,8.0001},TRUE,TRUE)",
        "36923.076923216875,-73845.42307720297,0.384615384566132;2432.5212767486855,4865.06687910542,0.2106625212803363;0.9981684981689677,0.19611613511304737,#N/A;272.5000000699821,1,#N/A;20.961538461548322,0.03846153845167905,#N/A")]
    [TestCase("LINEST({1;2;4;7},{1,2;2,4;5,10;4,8.000001},FALSE,TRUE)",
        "0.5760869444706973,0,0;0.12722497388199994,0,#N/A;0.8723602878071789,1.7257635849576338,#N/A;20.503656882804627,3,#N/A;61.065220146502526,8.934779853497473,#N/A")]
    [TestCase("LINEST({1;2;4},{0,1;0,2;0,5},FALSE,TRUE)",
        "0.8333333333333333,0,0;0.0539182785059847,0,#N/A;0.9958468846327874,0.2953225739957377,#N/A;119.8915508698137,1,#N/A;20.912784577288534,0.08721542271146797,#N/A")]
    [TestCase("LINEST({21.93;-9.39;50.95;-1.489;11.5;-19.713;34.527;4.2},{-14.716,0.0,47.7;38.3,-1.541,19.516;-13.86,41.4,-13.8;6.54,29.7,-19.0;19.0,35.375,3.27;17.173,41.4,5.0;55.0,3.0,45.592;59.517,-3.2,-14.0},TRUE,TRUE)",
        "0.15920282598388186,-0.05727625534070792,-0.26219925990314846,16.60436950342481;0.5177306634435758,0.7808336476721466,0.47360457387196236,26.467167213660524;0.1205759945925439,29.010284135972793,#N/A,#N/A;0.18281055759396886,4,#N/A,#N/A;461.55822327550186,3366.3863425994987,#N/A,#N/A")]
    [TestCase("LOGEST({1;2;4;7},{1,2;2,4;5,10;4,8.0001},TRUE,TRUE)",
        "#NUM!,0,0.8521803964303293;3372.190529623315,6744.414781699904,0.2920401543352045;0.9654270448261177,0.27187469226106625,#N/A;13.96217129792016,1,#N/A;2.064051470969348,0.07391584829204947,#N/A")]
    [TestCase("LOGEST({1;2;4;7},{3,1;3,2;3,5;3,4},TRUE,TRUE)",
        "1.4956115235716423,1,0.8176936001140143;0.21462757435668214,0,0.7278375163823867;0.7845383544489951,0.6787119836442637,#N/A;1.8205986323985364,1,#N/A;1.6773173625190663,0.4606499567423312,#N/A")]
    [TestCase("LOGEST({5;6},{0;0},FALSE,TRUE)",
        "1,1;0,#N/A;0.4465484842201382,1.791759469228055;0.806843005192446,1;2.5902903939802346,3.210401995568401")]
    [TestCase("LOGEST({1;2;4;7},{1,2;2,4;5,10;4,8.000001},FALSE,TRUE)",
        "1.1912644264490293,1,1;0.031647010344629745,0,#N/A;0.910670306570389,0.42928095293770485,#N/A;30.58345791664346,3,#N/A;5.635984968122166,0.552846409665312,#N/A")]
    [TestCase("LINEST({-549755813888;10000000000;100;360;0.0001;-0.1},{1E-10;1E200;3E-10;4E-10;5E-10;6E-10},FALSE,TRUE)",
        "1.1494252873563217E228,0;4.794633014853841E18,#N/A;0.9996692371952105,4472135954.999579;15111.572745182864,5;3.022314549036573E23,1E20")]
    [TestCase("LINEST({-549755813888;10000000000;100;360;0.0001;-0.1},{-0.5;-1.79769313486231E308;10000000000;-1E-10;1E-10;1E-10},TRUE,TRUE)",
        "0,-89959302238.01665;0,91142805758.45662;0.21439088998900827,223253367833.81906;1.0915906511624267,4;5.440713355218229E22,1.9936826499657004E23")]
    [TestCase("LINEST({-549755813888;10000000000;100;360;0.0001;-0.1},{1.79769313486231E308,1;1,2;2,3;3,4;4,5;5,6},FALSE,TRUE)",
        "-5821492441.193394,361837209207.9666,0;20176340213.681793,179179836165.93497,#N/A;0.5098795378223004,192470018709.56216,#N/A;2.0806294663022533,4,#N/A;1.5415262249542045E23,1.4817883240823686E23,#N/A")]
    public void Block_of_statistics_has_the_digits_of_Excel(string formula, string expected)
    {
        var rows = expected.Split(';').Select(row => row.Split(',')).ToList();
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Range(1, 1, rows.Count, rows[0].Length).FormulaArrayA1 = formula;
        for (var row = 0; row < rows.Count; ++row)
        {
            for (var column = 0; column < rows[row].Length; ++column)
                AssertValue(rows[row][column], ws.Cell(row + 1, column + 1).Value, $"Row {row}, column {column}");
        }
    }

    [TestCase("TREND({186.1;221.376;484.85;161.1;277.7;357.56},{95.7;60.86;82;38.19;56.6;32.544},96.2)", "299.8775013725988")]
    [TestCase("TREND({358.2857;23.883;0.2908},{55.551;74.55;6},56.051)", "145.97173968002141")]
    [TestCase("TREND({472.0709;-40.857;185.9},{3;96.95;43.6},3.5)", "445.09875561474064")]
    [TestCase("INDEX(GROWTH({2;0.125;16;0.942033634143355},{-5;-2;-0.5;1},{0;-1.625;-5;1;-9.5;8.5;0.25},0),7,1)", "0.9937973208248951")]
    // The sum of the x-values is not finite.
    [TestCase("LOGEST({1;2;5},{1.7E308;1.7E308;2})", "#NUM!")]
    [TestCase("GROWTH({1;2;5},{1.7E308;1.7E308;2},5,FALSE)", "#NUM!")]
    // The squares of all numbers are too small for a function.
    [TestCase("LINEST({1E-7;2E-7},{1E-7;2E-7},FALSE)", "0")]
    // A product that is not finite is 0, but a sum of the variance of the constant that is not finite is an error.
    [TestCase("INDEX(LINEST(3E151*{1;-1;2;-2;0.5},1E150*(1+{0,3;1,1;2,4;3,1;4,5}/1024),TRUE,TRUE),2,3)", "8.106306616916322E153")]
    [TestCase("INDEX(LINEST(4E151*{1;-1;2;-2;0.5},1E150*(1+{0,3;1,1;2,4;3,1;4,5}/1024),TRUE,TRUE),2,3)", "#NUM!")]
    [TestCase("INDEX(LINEST(6E151*{1;-1;2;-2;0.5},1E150*(1+{0,3;1,1;2,4;3,1;4,5}/1024),TRUE,TRUE),2,3)", "5.971947799751816E153")]
    public void Single_value_has_the_digits_of_Excel(string formula, string expected)
    {
        using var wb = new XLWorkbook();
        AssertValue(expected, wb.AddWorksheet().Evaluate(formula), formula);
    }

    private static void AssertValue(string expected, XLCellValue actual, string message)
    {
        if (expected.StartsWith('#'))
        {
            Assert.AreEqual(expected, actual.ToString(CultureInfo.InvariantCulture), message);
            return;
        }

        // The exponential and the logarithm of the operating system can have a different last digit.
        Assert.That(actual.GetNumber(), Is.EqualTo(double.Parse(expected, CultureInfo.InvariantCulture)).Within(2).Ulps, message);
    }
}
