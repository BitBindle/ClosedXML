using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

/// <summary>
/// The numbers are recorded results of Excel for Windows from the repository DnaCalc/DnaCalc.
/// </summary>
[TestFixture]
[Issue("381")]
public class InternalRateOfReturnTests
{
    // The digits depend on the guess, because the search stops before the rate is exact.
    [TestCase("IRR({-1000;1210},0.75)", 0.20999999999999996)]
    [TestCase("IRR({-1000;1210},0.105)", 0.20999999999999974)]
    [TestCase("IRR({-1000;1210},1.5)", 0.20999999999999996)]
    [TestCase("IRR({-1000;1000;1},0.1)", 0.000999001995014126)]
    [TestCase("IRR({-1000;300;420;680},0)", 0.16340560068827847)]
    [TestCase("IRR({-1000;300;420;680},0.11)", 0.16340560068522914)]
    [TestCase("IRR({-1000;300;420;680},-0.1)", 0.16340560068898813)]
    [TestCase("IRR({-1000;0;0;0;2000},0.1)", 0.1892071150022525)]
    [TestCase("IRR({-100;10;20;30;60},-0.75)", 0.05982296573852319)]
    [TestCase("IRR({-1000;999.999999;1.1E-05},2)", 9.99999993922529E-09)]
    [TestCase("IRR({-5000;100;600;900;1200;3500},2)", 0.05740290086371691)]
    [TestCase("IRR({-1E-150;2.5E-151;3.25E-151;6.75E-151},0.1)", 0.10144957824279732)]
    public void Result_has_the_digits_of_excel(string formula, double expected)
    {
        Assert.AreEqual(expected, (double)XLWorkbook.EvaluateExpr(formula));
    }

    [TestCase("IRR({0;0;-1000;1210},0.75)", 0.20999999999999996)]
    [TestCase("IRR({0;-1000;300;420;680},0)", 0.16340560068827847)]
    public void Zero_before_the_first_cash_flow_does_not_change_the_result(string formula, double expected)
    {
        Assert.AreEqual(expected, (double)XLWorkbook.EvaluateExpr(formula));
    }

    [TestCase("IRR({0,0})", XLError.NumberInvalid)]
    [TestCase("IRR(VSTACK(-1,2^53+4))", XLError.DivisionByZero)] // No discount is so near to 1
    [TestCase("IRR({-1E-100;2})", XLError.DivisionByZero)]
    [TestCase("IRR({-1E-07;1000})", XLError.NumberInvalid)]
    [TestCase("IRR({-1E+150;2E+149;3E+149;7E+149},0.0791)", XLError.NumberInvalid)] // The value stays above the accuracy
    [TestCase("IRR({-1.79769313486231E+308;1.79769313486231E+308})", XLError.NumberInvalid)]
    [TestCase("IRR({-1000;1210},-1)", XLError.IncompatibleValue)]
    [TestCase("IRR({-1000;1210},1E+16)", XLError.IncompatibleValue)] // The sum with 1 is the same number
    [TestCase("IRR({-1000;1210},1E+15)", 0.20999999999999996)]
    public void Search_without_a_rate_has_the_error_of_excel(string formula, object expected)
    {
        Assert.AreEqual(XLCellValue.FromObject(expected), XLWorkbook.EvaluateExpr(formula));
    }

    // These errors are from the steps of the search, not from recorded results.
    [TestCase("IRR(-1)", XLError.NumberInvalid)] // The value does not depend on the discount
    [TestCase("IRR({1;1;1;1})", XLError.NumberInvalid)]
    [TestCase("IRR(SEQUENCE(30,1,-1),-0.999999999999999)", XLError.DivisionByZero)] // A power of the growth is too small
    [TestCase("IRR({-1E-306;2E-306})", XLError.DivisionByZero)] // The difference of two values is too small
    [TestCase("IRR({1.7E+308;1.7E+308})", XLError.NumberInvalid)] // The sum is too large
    public void Search_stops_with_an_error(string formula, XLError expected)
    {
        Assert.AreEqual(expected, XLWorkbook.EvaluateExpr(formula));
    }
}
