using System.Linq;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

/// <summary>
/// The numbers are recorded results of Excel for Windows from the repository DnaCalc/DnaCalc.
/// </summary>
[TestFixture]
[Issue("381")]
public class AnnuityTests
{
    // The exact value has other digits, because the formula of Excel has a rounding error.
    [TestCase("CUMIPMT(0.014,18,38101.92,3,16,0)", -4127.037604688627)]
    [TestCase("CUMIPMT(0.0013,78,82226.63,11,56,1)", -2917.7632232966935)]
    [TestCase("CUMIPMT(0.1638,8,86381.53,8,8,1)", -2434.6035491227303)]
    [TestCase("CUMIPMT(0.0981,79,36958.1,77,78,1)", -1372.5990282192324)]
    [TestCase("CUMPRINC(0.05,360,1E-300,1,12,1)", -4.761904874011844E-302)]
    [TestCase("CUMPRINC(0.05/12,360,200000,1,12,0)", -2950.7306911349597)]
    [TestCase("CUMPRINC(0.0112,79,51438.43,17,19,0)", -1480.6981960552166)]
    [TestCase("CUMPRINC(0.037,235,52216.43,11,11,0)", -0.5443444395570962)]
    [TestCase("FV(0.0001,5,1,0,1)", -5.001500200012262)]
    [TestCase("FV(0.9,360,0,1,0)", -2.2454135703741415E+100)]
    [TestCase("FV(0.02,240,1,0,0)", -5744.436757647185)]
    [TestCase("FV(5E-07,300,0,1,0)", -1.0001500112130852)]
    [TestCase("PMT(0.045,1,1000,0,1)", -999.9999999999999)]
    [TestCase("PMT(0.08/12,10,10000)", -1037.0320893591522)]
    [TestCase("PMT(0.00445575026252135,6,1,0,1)", -0.16852458043035262)]
    [TestCase("PMT(-1.51811722648992E-05,32,1.25,0,0)", -0.03905271602754588)]
    [TestCase("PMT(2.95167697940574E-05,32,1,-1000,1)", 31.203518886644563)]
    [TestCase("PPMT(0.1/12,1,24,2000)", -75.62318600836633)]
    [TestCase("PPMT(0.05/12,12,360,200000)", -251.5564719376004)]
    [TestCase("PV(1.5E-06,10,-120,0,0)", 1199.9901000266505)]
    [TestCase("PV(0.0045,7,33.3,-250,1)", 12.274324421423213)]
    [TestCase("PV(1.5E-06,360,-599.55,0,0)", 215779.57242903527)]
    [TestCase("RATE(48,-200,8000)", 0.007701472488201368)]
    [TestCase("RATE(TRUE,-200,8000)", -0.975)]
    [TestCase("RATE(10,-120,1000,0,0,0)", 0.034601537996529985)] // The digits depend on the guess
    [TestCase("RATE(10,-120,1000,0,0,2)", 0.03460153800249744)]
    [TestCase("RATE(10,-120,1000,0,0,-0.1)", 0.03460153799653357)]
    public void Result_has_the_digits_of_excel(string formula, double expected)
    {
        // The exponential function of another platform can have a different last digit.
        Assert.That((double)XLWorkbook.EvaluateExpr(formula), Is.EqualTo(expected).Within(2).Ulps);
    }

    [TestCase("RATE", 13788363708.603157, -0.025, -1000, -1E+300)] // The first step is too large, so the search starts again
    [TestCase("RATE", 538552409.2316537, -0.025, -49.75, -1E+305)]
    [TestCase("RATE", 0.099, -1.7976931348623157E+308, -2.225073858507202E-308, -360)] // The growth is always zero
    [TestCase("RATE", 3.2773094939950784E-05, 1, -9.54857671874522E-07, 0.02913541347331067, -0.02913541347331067, 0, -2.225073858507519E-308)]
    [TestCase("RATE", -3.806061716331818E-13, 0.5, -0.02844237741371291, 4252729.213138921, -4252729.198917734, 0)] // The last step is only exact to 1E-4
    [TestCase("RATE", 0.19645959859889425, 2, 111.62969795945834, -241.49522323726276, 100.51405083417292, 0, 0)]
    public void Search_of_the_rate_has_the_steps_of_excel(string function, double expected, params double[] arguments)
    {
        Assert.That((double)EvaluateWithCells(function, arguments), Is.EqualTo(expected).Within(1E-12).Percent);
    }

    [TestCase("RATE", XLError.DivisionByZero, -3.6533663420871516, -2.472788113409486E-304, -5.835492038652316E-298, -2.225073858507337E-308, 0, -0.799781887701475)] // The values are too small for a secant
    [TestCase("RATE", XLError.DivisionByZero, 1E-12, 1.2702926122619002E-262, -2.225073858507202E-308)]
    [TestCase("RATE", XLError.NumberInvalid, -470.27158205506043, -89.93668517396877, 501.72025887051115, 0, 0, -0.7772835572528994)]
    public void Search_of_the_rate_has_the_errors_of_excel(string function, XLError expected, params double[] arguments)
    {
        Assert.AreEqual(expected, EvaluateWithCells(function, arguments));
    }

    [TestCase("IPMT(-1,1,1,0,0,1)", 0)] // The first payment has no interest, also for a rate that is an error for PMT
    [TestCase("IPMT(-1.5,1,1,0,0,1)", 0)]
    [TestCase("PV(-2,3,-100)", -100)]
    [TestCase("PV(-2,2,100)", 0)]
    public void Rate_can_be_below_minus_one(string formula, double expected)
    {
        Assert.AreEqual(expected, (double)XLWorkbook.EvaluateExpr(formula));
    }

    // Excel does not use the growth, which is too large for a double here.
    [TestCase("IPMT(1E+300,1,20,1,-1,0)", -1E+300)]
    [TestCase("IPMT(1E+300,1,256,1,0,0)", -1E+300)]
    [TestCase("PMT(12,360,1000)", -12000)]
    [TestCase("PPMT(12,1,360,1000)", 0)]
    [TestCase("PPMT(0.1,1,10000,1000)", 0)]
    [TestCase("CUMIPMT(2,1.6E+308,99.5,1,1,0)", -199)]
    [TestCase("CUMIPMT(3,1.2E+308,99.5,1,1,0)", -298.5)]
    [TestCase("CUMPRINC(2,1.6E+308,99.5,1,1,0)", 0)]
    public void Loan_can_have_a_very_large_rate_or_number_of_periods(string formula, double expected)
    {
        Assert.That((double)XLWorkbook.EvaluateExpr(formula), Is.EqualTo(expected).Within(2).Ulps);
    }

    [TestCase("PMT(0.1,0,1000)", XLError.NumberInvalid)]
    [TestCase("PMT(0,0,1000)", XLError.NumberInvalid)]
    [TestCase("PPMT(-1,2,3,1000)", XLError.NumberInvalid)]
    [TestCase("IPMT(-1,2,3,1000)", XLError.NumberInvalid)]
    [TestCase("PV(-1,3,-100)", XLError.DivisionByZero)]
    [TestCase("PV(-2,2.5,0,-100)", XLError.NumberInvalid)]
    [TestCase("PV(0.1,10000,1)", XLError.NumberInvalid)]
    [TestCase("CUMIPMT(1E+200,2,1E+200,1,2,0)", XLError.NumberInvalid)]
    [TestCase("PMT(2,1.7E+308,99.5)", XLError.NumberInvalid)] // The number of periods is too large for the exponent
    [TestCase("IPMT(2,1,1.7E+308,99.5)", XLError.NumberInvalid)]
    [TestCase("PPMT(2,1,1.7E+308,99.5)", XLError.NumberInvalid)]
    [TestCase("CUMIPMT(2,1.7E+308,99.5,1,1,0)", XLError.NumberInvalid)]
    [TestCase("CUMPRINC(2,1.7E+308,99.5,1,1,0)", XLError.NumberInvalid)]
    public void Annuity_without_a_value_is_an_error(string formula, XLError expected)
    {
        Assert.AreEqual(expected, XLWorkbook.EvaluateExpr(formula));
    }

    // The sum has only the periods that are completely in the interval.
    [TestCase("CUMPRINC(0.1,2.9,1000,1.9,2.9,1)", "PPMT(0.1,2,2.9,1000,0,1)")]
    [TestCase("CUMPRINC(0.1,12,1000,1.9,3.2,0)", "CUMPRINC(0.1,12,1000,2,3,0)")]
    [TestCase("CUMIPMT(0.1,12,1000,1.9,3.2,0)", "CUMIPMT(0.1,12,1000,2,3,0)")]
    [TestCase("CUMPRINC(0.1,12,1000,1.2,1.8,0)", "0")]
    [TestCase("CUMIPMT(0.1,12,1000,1.2,1.8,0)", "0")]
    [TestCase("CUMIPMT(0.1,12,1000,1,1,1)", "0")]
    public void Sum_has_only_complete_periods(string sum, string expected)
    {
        Assert.That((double)XLWorkbook.EvaluateExpr(sum), Is.EqualTo((double)XLWorkbook.EvaluateExpr(expected)).Within(1E-10));
    }

    private static XLCellValue EvaluateWithCells(string function, double[] arguments)
    {
        // A constant of a formula has only 15 digits, but the number of a cell has all of them.
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        for (var i = 0; i < arguments.Length; i++)
            ws.Cell(i + 1, 1).Value = arguments[i];

        var references = string.Join(",", Enumerable.Range(1, arguments.Length).Select(static row => $"A{row}"));
        return ws.Evaluate($"{function}({references})");
    }
}
