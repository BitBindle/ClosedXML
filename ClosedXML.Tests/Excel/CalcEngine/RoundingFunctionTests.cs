using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

/// <summary>
/// The expected results are the recorded results of Excel in the repository <c>DnaCalc/DnaCalc</c>.
/// </summary>
[TestFixture]
[SetCulture("en-US")]
[Issue("377")]
public class RoundingFunctionTests
{
    [TestCase("MOD({0},{1})", 597.09292, -2.0599, -0.27807999999990507)]
    [TestCase("MOD({0},{1})", 805.276079, 14.859268, 2.875606999999974)]
    [TestCase("MOD({0},{1})", 740.93, 9.8, 5.929999999999897)]
    [TestCase("MOD({0},{1})", -760.8675, 30.2, 24.33250000000003)]
    [TestCase("MOD({0},{1})", 792, -9.4, -7.00000000000003)]
    [TestCase("MOD({0},{1})", 10, 0.1, 0.09999999999999945)]
    [TestCase("MOD({0},{1})", -5, 9.99999999999999E307, 0)]
    [TestCase("CEILING({0},{1})", 1.3000000000000027, 0.1, 1.3)]
    [TestCase("FLOOR({0},{1})", 1.299999999999998, 0.1, 1.3)]
    [TestCase("QUOTIENT({0},{1})", 5.645402848625138E-10, -1.19353125763745E-12, -472)]
    [TestCase("QUOTIENT({0},{1})", 0.7, 0.1, 6)]
    [TestCase("ROUND({0},{1})", 1.5601110979480255E-87, -423472252940.28467, 1.56011109794803E-87)]
    [TestCase("ROUND({0},{1})", 123456789012345.5, 4294967289.25, 0)]
    [TestCase("ROUND({0},{1})", -1.0953219429650057E58, 2147483447.565698, -1.09532194296501E58)]
    [TestCase("ROUNDUP({0},{1})", -1.125, 2, -1.1300000000000001)]
    [TestCase("ROUNDUP({0},{1})", 3.535, 2, 3.5399999999999996)]
    [TestCase("ROUNDUP({0},{1})", 123456789012345.5, 10737418246.25, 123456789012346)]
    [TestCase("ROUNDUP({0},{1})", 1.00000014705586E-146, 324, 1.00000014705586E-146)]
    [TestCase("ROUNDUP({0},{1})", 1.000034766779039E-305, 305, 1E-305)]
    [TestCase("ROUNDUP({0},{1})", -1.0011125369292536E-305, 305, -2E-305)]
    [TestCase("ROUNDUP({0},{1})", 7.875000000004998E-298, 307, 7.875E-298)]
    [TestCase("ROUNDUP({0},{1})", 1.23456789012345E-98, 40000, 1.23E-98)] // The function uses 100 places and adds nothing
    [TestCase("ROUNDDOWN({0},{1})", 0.01234567890123456, 99, 0.0123456789012346)]
    [TestCase("ROUNDDOWN({0},{1})", 5.684199193997252E-135, 914110678720.417, 0)]
    [TestCase("TRUNC({0},{1})", 123456789012345.5, 2147483645.75, 123456789012346)]
    [TestCase("TRUNC({0},{1})", 11.25, 65537, 11.2)]
    [TestCase("INT({0})", 99999999999999.95, 0, 100000000000000)]
    [TestCase("INT({0})", 2.9999999999999996, 0, 3)]
    [TestCase("INT({0})", -3.0000000000000004, 0, -3)]
    [TestCase("INT({0})", 4503599627370495.5, 0, 4503599627370495)]
    [TestCase("INT({0})", -1125899906842623.875, 0, -1125899906842625)]
    [TestCase("INT({0})", -2.2250738585072014E-308, 0, -1)]
    [TestCase("INT({0})", -1.390671161567E-309, 0, -1)] // This is -2^-1026
    [TestCase("INT({0})", -1.39067116156E-309, 0, 0)]
    [TestCase("INT({0})", 2.2250738585072014E-308, 0, 0)]
    public void Result_has_the_rounding_of_Excel(string formula, double first, double second, double expected)
    {
        Assert.AreEqual(expected, Calculate(formula, first, second));
    }

    [TestCase("ROUND({0},{1})", 1.7976931348623157E308, 0)]
    [TestCase("ROUNDUP({0},{1})", -1.7976931348623157E308, 309)]
    [TestCase("ROUNDUP({0},{1})", 11.25, -65535)]
    [TestCase("FLOOR({0},{1})", 1.7976931348623157E308, 1)]
    [TestCase("MOD({0},{1})", 1125900000000, 1)]
    public void Result_out_of_range_is_an_error(string formula, double first, double second)
    {
        Assert.AreEqual(XLError.NumberInvalid, Calculate(formula, first, second));
    }

    // The number is above the largest double.
    [TestCase("ROUND(1E999,0)", XLError.NumberInvalid)]
    [TestCase("ROUND(-1E999,2)", XLError.NumberInvalid)]
    [TestCase("ROUNDUP(1E999,0)", XLError.NumberInvalid)]
    [TestCase("ROUNDDOWN(1E999,0)", XLError.NumberInvalid)]
    [TestCase("TRUNC(1E999)", XLError.NumberInvalid)]
    [TestCase("INT(1E999)", XLError.NumberInvalid)]
    [TestCase("MOD(1E999,2)", XLError.NumberInvalid)]
    [TestCase("MOD(5,1E999)", XLError.DivisionByZero)]
    [TestCase("QUOTIENT(5,1E999)", XLError.NumberInvalid)]
    [TestCase("CEILING(1E999,2)", XLError.NumberInvalid)]
    [TestCase("FLOOR(1E999,2)", XLError.NumberInvalid)]
    [TestCase("MROUND(1E999,2)", XLError.NumberInvalid)]
    [TestCase("FIXED(1E999,2)", XLError.IncompatibleValue)]
    [TestCase("DOLLAR(1E999,2)", XLError.IncompatibleValue)]
    public void Number_that_is_too_large_is_an_error(string formula, XLError expected)
    {
        Assert.AreEqual(expected, XLWorkbook.EvaluateExpr(formula));
    }

    // The text of such a number has more than 255 characters.
    [TestCase("FIXED({0},{1})", 1.7976931348623157E308, 2)]
    [TestCase("DOLLAR({0},{1})", -1.7976931348623157E308, 2)]
    [TestCase("FIXED({0},{1})", 1.7976931348623157E308, -308)]
    public void Text_of_a_number_out_of_range_is_an_error(string formula, double first, double second)
    {
        Assert.AreEqual(XLError.IncompatibleValue, Calculate(formula, first, second));
    }

    [TestCase("GCD({0},{1})", 1, 9007199254740992, 1)]
    [TestCase("GCD({0},{1},{2})", 2147483648, 0, 2147483648.000001, 9007199254740992)]
    [TestCase("LCM({0},{1})", 9007199254740992, 9007199254740992, 1)]
    [TestCase("LCM({0},{1},{2})", 9007199254740992, 3002399751580331, 3, 3)]
    [TestCase("LCM({0},{1},{2})", 0, 0, 9007199254740992, 7)]
    [TestCase("GCD({0},)", 8, 8)]
    [TestCase("GCD({0},,{1})", 2, 6, 8)]
    [TestCase("LCM({0},,{1})", 24, 6, 8)]
    [TestCase("LCM({0},)", 6, 6)]
    public void Divisor_functions_accept_large_numbers_and_omitted_arguments(string formula, double expected, params double[] arguments)
    {
        Assert.AreEqual(expected, Calculate(formula, arguments));
    }

    [TestCase("IMPRODUCT(\"1+i\",)", "1+i")]
    [TestCase("IMSUM(\"4-i\",)", "4-i")]
    [TestCase("MULTINOMIAL(2,)", 1)]
    [TestCase("GCD(4,)", 4)]
    public void Omitted_argument_after_the_first_one_has_no_effect(string formula, object expected)
    {
        Assert.AreEqual(XLCellValue.FromObject(expected), XLWorkbook.EvaluateExpr(formula));
    }

    [TestCase(3, 3, 3002399751580331)]
    [TestCase(3, 3002399751580331, 2)]
    public void Order_of_the_numbers_can_make_the_multiple_too_large(double first, double second, double third)
    {
        Assert.AreEqual(XLError.NumberInvalid, Calculate("LCM({0},{1},{2})", first, second, third));
    }

    [TestCase("MROUND(#REF!,)", XLError.CellReference)]
    [TestCase("MROUND(\"x\",)", XLError.IncompatibleValue)]
    [TestCase("QUOTIENT(#NUM!,)", XLError.NumberInvalid)]
    [TestCase("QUOTIENT(FALSE,)", XLError.IncompatibleValue)]
    [TestCase("MROUND(4,)", XLError.NoValueAvailable)]
    public void Error_before_an_omitted_argument_is_the_result(string formula, XLError expected)
    {
        Assert.AreEqual(expected, XLWorkbook.EvaluateExpr(formula));
    }

    /// <summary>
    /// The arguments are in cells, because a number in the text of a formula can lose digits.
    /// </summary>
    private static XLCellValue Calculate(string formula, params double[] arguments)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        for (var i = 0; i < arguments.Length; ++i)
            ws.Cell(i + 1, 1).Value = arguments[i];

        return ws.Evaluate(string.Format(formula, "A1", "A2", "A3"));
    }
}
