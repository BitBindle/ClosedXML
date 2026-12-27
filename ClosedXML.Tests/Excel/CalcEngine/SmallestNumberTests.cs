using System.Globalization;
using System.Linq;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

/// <summary>
/// Functions with numbers near the smallest normal double, 2.2250738585072014E-308. The expected results are recorded results of
/// Excel in the repository <c>DnaCalc/DnaCalc</c>.
/// </summary>
[TestFixture]
[SetCulture("en-US")]
public class SmallestNumberTests
{
    [TestCase("TRUNC({0},{1})", 2.2250738585072014E-308, 1, 2.2250738585071984E-308)]
    [TestCase("TRUNC({0},{1})", 2.2250738585072043E-308, 15, 2.2250738585071984E-308)]
    [TestCase("TRUNC({0},{1})", -2.2250738585072014E-308, 32768, -2.2250738585071984E-308)]
    [TestCase("ROUNDDOWN({0},{1})", 2.225073858507205E-308, 308, 2.2250738585071984E-308)]
    [TestCase("ROUNDDOWN({0},{1})", -2.2250738585072014E-308, -500, -2.2250738585071984E-308)]
    [TestCase("ROUNDUP({0},{1})", -2.2250738585072014E-308, 0, -2.2250738585071984E-308)]
    [TestCase("ROUNDUP({0},{1})", 2.225073858507203E-308, 323, 2.2250738585071984E-308)]
    [Issue("392")]
    public void Rounding_gives_the_smallest_result_of_Excel(string formula, double number, double places, double expected)
    {
        Assert.AreEqual(expected, Calculate(formula, number, places));
    }

    [TestCase("T.INV({0},{1})", 1.390671161567E-309, 1, XLError.DivisionByZero)]
    [TestCase("T.INV({0},{1})", 1.390671161567E-309, 2, XLError.NumberInvalid)]
    [TestCase("T.INV({0},{1})", 1.390671161567E-309, 100, XLError.NumberInvalid)]
    [TestCase("T.INV({0},{1})", 5E-324, 1, XLError.DivisionByZero)]
    [TestCase("T.INV({0},{1})", 5E-324, 5, XLError.NumberInvalid)]
    [TestCase("TINV({0},{1})", 2.2250738585072014E-308, 1, XLError.DivisionByZero)]
    [TestCase("TINV({0},{1})", 2.2250738585072014E-308, 3, XLError.NumberInvalid)]
    [Issue("381")]
    public void Inverse_of_the_t_distribution_has_an_error_for_the_smallest_probabilities(string formula, double probability, double degrees, XLError expected)
    {
        Assert.AreEqual(expected, Calculate(formula, probability, degrees));
    }

    [TestCase("CHISQ.INV({0},2)", 2.225073858507201E-308)]
    [TestCase("GAMMAINV({0},1,1E+100)", 5E-324)]
    [Issue("381")]
    public void Inverse_of_the_exponential_distribution_has_no_negative_zero(string formula, double probability)
    {
        Assert.IsFalse(double.IsNegative(Calculate(formula, probability).GetNumber()));
    }

    [TestCase(2.2393780849826073E-306, 3.908452077995188E-308)]
    [TestCase(-1.0379416315201243E-306, 0)]
    [TestCase(0.011446889856804844, 0.00019978591711438678)]
    [TestCase(1.5347200570097708E+69, 2.678591809121558E+67)]
    [TestCase(-1.0464699552135304E-303, -1.8264346241673705E-305)]
    [Issue("381")]
    public void Radians_multiplies_by_one_factor(double angle, double expected)
    {
        Assert.AreEqual(expected, Calculate("RADIANS({0})", angle));
    }

    [TestCase(-1.5490426310545828E+306, -8.875360504526831E+307)]
    [TestCase(-2.9588316586987226E+306, -1.6952856633312965E+308)]
    [TestCase(-7445272.669172906, -426582701.2677088)]
    [Issue("381")]
    public void Degrees_multiplies_by_one_factor(double number, double expected)
    {
        Assert.AreEqual(expected, Calculate("DEGREES({0})", number));
    }

    [TestCase(1.1102230246251466E-16, 0)]
    [TestCase(-1.1102230246251615E-16, -5.551115123125783E-17)]
    [TestCase(1.110223024625268E-16, 0)]
    [TestCase(1E-310, 0)]
    [TestCase(0.5000000000000505, 0.5493061443341222)]
    [Issue("381")]
    public void Fisher_rounds_the_sum_and_the_difference(double number, double expected)
    {
        Assert.AreEqual(expected, Calculate("FISHER({0})", number));
    }

    [TestCase("+1E-309")]
    [TestCase("-1E-309")]
    [TestCase("1E-308+1E-308")]
    [TestCase("2E-308-1E-308")]
    [TestCase("SUM({1E-308,-2.22507385850719E-308})")] // Not recorded
    [TestCase("2.2250738585072014E-308")] // Not recorded. The first 15 digits are below the smallest number
    [TestCase("SUM({-2.2250738585072014E-308})")] // Not recorded
    [Issue("392")]
    public void Number_in_a_formula_below_the_smallest_number_is_zero(string formula)
    {
        Assert.AreEqual(0, XLWorkbook.EvaluateExpr(formula));
    }

    [TestCase(1E-300, 0, 1E-300, 1E-300, 2)]
    [TestCase(0, 100, 1E-12, 5E-13, -199999999999900)]
    [TestCase(1.6940236810036933E-91, 1.6428983076102117E-91, 4.7070311349537164E-107, 8.037087895763967E-108, 217229807611987.62)]
    [TestCase(8.694637003273183E+160, 8.249301180500614E+160, 3.842295700920467E+71, 3.842295700920467E+71, 0)]
    [TestCase(100, 0, 1E+154, 1E+154, 0)]
    [TestCase(-100, 0, 4503599627370496, 2251799813685248, -2.2204460492503134E-14)]
    [TestCase(1.7279291463120404E-298, 1.7279291463120401E-298, 6063796423341.627, 706480724611.9482, 0)]
    [TestCase(30000, 7500, 10, 0.5, 4295.454545454545)] // Not recorded
    [Issue("381")]
    public void Syd_accepts_each_positive_period(double cost, double salvage, double life, double period, double expected)
    {
        Assert.AreEqual(expected, Calculate("SYD({0},{1},{2},{3})", cost, salvage, life, period));
    }

    [TestCase(100, 0, 2.2250738585072014E-308, 2.2250738585072014E-308, XLError.DivisionByZero)]
    [TestCase(100, 0, 1.7976931348623157E+308, 1.7976931348623157E+308, XLError.DivisionByZero)]
    [TestCase(1.7700300283074243E+277, 0, 1.0816317558586404E-37, 5.372204593101509E-38, XLError.NumberInvalid)]
    [Issue("381")]
    public void Syd_out_of_range_is_an_error(double cost, double salvage, double life, double period, XLError expected)
    {
        Assert.AreEqual(expected, Calculate("SYD({0},{1},{2},{3})", cost, salvage, life, period));
    }

    /// <summary>
    /// The arguments are in cells, because a number in the text of a formula can lose digits.
    /// </summary>
    private static XLCellValue Calculate(string formula, params double[] arguments)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(arguments);
        var cells = Enumerable.Range(1, 4).Select(row => (object)$"A{row}").ToArray();
        return ws.Evaluate(string.Format(CultureInfo.InvariantCulture, formula, cells));
    }
}
