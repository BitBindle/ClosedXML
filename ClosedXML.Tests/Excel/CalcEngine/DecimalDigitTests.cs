using System;
using System.Globalization;
using ClosedXML.Excel;
using ClosedXML.Excel.CalcEngine.Functions;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

/// <summary>
/// Tests of the 15 digits that Excel uses for a number. The expected values are results of Excel, if the test has no other text.
/// </summary>
[TestFixture]
[Issue("339")]
public class DecimalDigitTests
{
    [TestCase(521310271410497.5, "521310271410498")]
    [TestCase(5758361573115.375, "5758361573115.38")]
    [TestCase(-6278515587045.875, "-6278515587045.88")]
    [TestCase(543212677140.0625, "543212677140.063")]
    [TestCase(5.248519552626765E-6, "5.24851955262677E-06")]
    [TestCase(0.3454756388408875, "0.345475638840888")]
    [TestCase(7200547821627.375, "7200547821627.37")]
    [TestCase(4037429.935952025, "4037429.93595202")]
    [TestCase(501322.0791015625, "501322.079101563")]
    [TestCase(0.6431372441484835, "0.643137244148484")]
    [TestCase(-7.112245929229445E-293, "-7.1122459292295E-293")]
    [TestCase(-5.450667950642545E-147, "-5.4506679506426E-147")]
    [TestCase(7.591536995034645E145, "7.5915369950346E+145")]
    [TestCase(7.837095588212045E291, "7.837095588212E+291")]
    [TestCase(1.000754386591645E-146, "1.0007543865916E-146")]
    [TestCase(1.001481783373145E-292, "1.0014817833731E-292")]
    [TestCase(999999999999999.5, "999999999999999")]
    [TestCase(1234567890123455, "1234567890123450")]
    [TestCase(100000000000001.5, "100000000000001")]
    [TestCase(1.785926199930045E267, "1.78592619993E+267")]
    [TestCase(-1.027685932541705E95, "-1.0276859325417E+95")]
    [TestCase(0.9999999999999999, "1")]
    public void Text_of_number_has_digits_of_Excel(double number, string expected)
    {
        Assert.AreEqual(expected, Evaluate("A1&\"\"", number).GetText());
    }

    [TestCase("ROUND", 9.99999999999999E-147, 9.999999999999996E-147, 161)]
    [TestCase("ROUND", 9.99999999999999E-293, 9.999999999999998E-293, 307)]
    [TestCase("ROUND", -9.99999999999999E-293, -9.999999999999996E-293, 308)]
    [TestCase("ROUND", 1.95324329998316E-301, 1.953243299983165E-301, 315)]
    [TestCase("ROUND", -6.02715035061691E145, -6.027150350616915E145, -131)]
    [TestCase("ROUND", 5997304689890270, 5997304689890275, -1)]
    [TestCase("ROUNDUP", 1.00055471324747E-292, 1.0005547132474549E-292, 306)]
    [TestCase("ROUNDUP", -1.000554713247461E-292, -1.0005547132474549E-292, 307)]
    [TestCase("ROUNDUP", -1.00148841978E-292, -1.001488419779901E-292, 305)]
    [TestCase("ROUNDUP", -1.000894374856101E-292, -1.0008943748561045E-292, 307)]
    [TestCase("ROUNDUP", 1.0006702747397401E-146, 1.0006702747397441E-146, 162)]
    [TestCase("ROUNDUP", -1.0006702747397401E-146, -1.0006702747397441E-146, 162)]
    [TestCase("ROUNDUP", 1.0000057592180802E-146, 1.000005759218075E-146, 162)]
    [TestCase("ROUNDUP", -1.0000057592180802E-146, -1.000005759218075E-146, 162)]
    [TestCase("ROUNDUP", 1.0000821510455E-146, 1.0000821510453984E-146, 159)]
    [TestCase("ROUNDUP", 1.0005489368633E-146, 1.0005489368632005E-146, 159)]
    [TestCase("ROUNDDOWN", 5.57451798335853E-295, 5.574517983358525E-295, 309)]
    [TestCase("TRUNC", 5.57451798335853E-295, 5.574517983358525E-295, 309)]
    [TestCase("ROUNDDOWN", 4.81882595141994E-308, 4.818825951419945E-308, 322)]
    [TestCase("ROUNDDOWN", 4.81882595141994E-308, 4.818825951419945E-308, 323)]
    [TestCase("TRUNC", 4.81882595141994E-308, 4.818825951419945E-308, 322)]
    [TestCase("TRUNC", 4.81882595141994E-308, 4.818825951419945E-308, 323)]
    [TestCase("ROUNDUP", 1E210, 6.849120898138882E-151, -2147483858.188972)]
    [TestCase("ROUNDUP", 9.39305142273359E257, 9.393051422733592E257, -830588933021.1798)]
    public void Rounding_uses_digits_of_Excel(string function, double expected, double number, double digits)
    {
        Assert.AreEqual(expected, Evaluate($"{function}(A1,B1)", number, digits).GetNumber());
    }

    [TestCase("FIXED(A1,2,TRUE)", "7200547821627.37")]
    [TestCase("TEXT(A1,\"0.00\")", "7200547821627.37")]
    [TestCase("ADDRESS(1,1,1,TRUE,A1)", "'7200547821627.37'!$A$1")]
    [SetCulture("en-US")]
    public void Text_functions_use_the_same_digits(string formula, string expected)
    {
        Assert.AreEqual(expected, Evaluate(formula, 7200547821627.375).GetText());
    }

    [TestCase("TEXT(A1,\"0\")", "1234567890123450")]
    [TestCase("FIXED(A1,-1,TRUE)", "1234567890123450")]
    [SetCulture("en-US")]
    public void Text_functions_use_15_digits_of_large_number(string formula, string expected)
    {
        Assert.AreEqual(expected, Evaluate(formula, 1234567890123455).GetText());
    }

    // Excel keeps the sign of a number that it rounds to zero if the position of the digit does not fit into 32 bits.
    [TestCase("($0)", -0.0001, -2147483646)]
    [TestCase("($0)", -0.001, -2147483647)]
    [TestCase("($0)", -1E-307, -2147483343)]
    [TestCase("($0)", -2.2250738585072053E-308, -2147483646)]
    [TestCase("($0)", -9.999999999999996E-147, -2147483503)]
    [TestCase("$0", -0.001, -2147483646)]
    [TestCase("$0", -5, -2147483647)]
    [TestCase("$0", -2.2250738585072014E-308, -2147483647)]
    [SetCulture("en-US")]
    public void Dollar_of_number_that_is_too_small_keeps_the_sign(string expected, double number, double places)
    {
        Assert.AreEqual(expected, Evaluate("DOLLAR(A1,B1)", number, places).GetText());
    }

    [TestCase("4022800.8089836", 4022800.8089835998)]
    [TestCase("1.5", 1.5)]
    [SetCulture("en-US")]
    public void Text_to_number_uses_steps_of_Excel(string text, double expected)
    {
        Assert.AreEqual(expected, XLWorkbook.EvaluateExpr($"VALUE(\"{text}\")").GetNumber());
        Assert.AreEqual(expected, XLWorkbook.EvaluateExpr($"IMREAL(\"{text}\")").GetNumber());
    }

    [TestCase("4022800.8089836", 4022800.8089835998)]
    [TestCase("4022800.808983600000001", 4022800.8089835998)]
    [TestCase("1E+126", 1.0000000000000001E+126)]
    [TestCase("100000E+121", 1.0000000000000001E+126)]
    [TestCase("2.5876317516494E-172", 2.5876317516494001E-172)]
    [TestCase("0.1", 0.1)]
    public void Number_in_formula_has_the_bits_of_the_same_text(string text, double expected)
    {
        Assert.AreEqual(expected, XLWorkbook.EvaluateExpr(text).GetNumber());
        Assert.AreEqual(-expected, XLWorkbook.EvaluateExpr($"INDEX({{1,-{text}}},2)").GetNumber());
        Assert.AreEqual(1, XLWorkbook.EvaluateExpr($"DELTA(VALUE(\"{text}\"),{text})").GetNumber());
    }

    [TestCase("ROUNDUP")]
    [TestCase("ROUNDDOWN")]
    [TestCase("TRUNC")]
    public void Directed_rounding_keeps_number_below_smallest_normal_number(string function)
    {
        foreach (var places in new[] { 0, 2, -1, 310, -308 })
        {
            Assert.AreEqual(double.Epsilon, Evaluate($"{function}(A1,B1)", double.Epsilon, places).GetNumber());
            Assert.AreEqual(-1E-310, Evaluate($"{function}(A1,B1)", -1E-310, places).GetNumber());
        }
    }

    [TestCase("CEILING.MATH(A1,B1)", -3.741444191567109E+50, -3.7414441915671115E+50, 4503599627370495.5)]
    [TestCase("CEILING.MATH(A1,B1)", 9.3843960360059E+254, 9.384396036005875E+254, 9007199254740991)]
    [TestCase("FLOOR.MATH(A1,B1)", 1.7422457186351997E+41, 1.742245718635205E+41, -0.9999999999999999)]
    [TestCase("CEILING.PRECISE(A1,B1)", 1.190852565885925E+139, 1.1908525658859223E+139, 9007199254740991)]
    [TestCase("FLOOR.PRECISE(A1,B1)", -4.851619038439711E+229, -4.8516190384397154E+229, 9007199254740991)]
    public void Multiple_rounds_the_quotient_and_the_product_two_times(string formula, double expected, double number, double significance)
    {
        Assert.AreEqual(expected, Evaluate(formula, number, significance).GetNumber());
    }

    [TestCase(126, 1.0000000000000001E+126)]
    [TestCase(210, 1E+210)]
    [TestCase(-5, 1E-5)]
    public void Power_of_10_is_the_nearest_number_except_for_126(double exponent, double expected)
    {
        Assert.AreEqual(expected, Evaluate("10^A1", exponent).GetNumber());
        Assert.AreEqual(expected, Evaluate("POWER(10,A1)", exponent).GetNumber());
    }

    [Test]
    public void Comparison_uses_digits_with_a_half_away_from_zero()
    {
        // The operators for a comparison round 1000000000000005 up, but ROUND rounds it down.
        Assert.AreEqual(true, Evaluate("A1=B1", 1000000000000005, 1000000000000010).GetBoolean());
        Assert.AreEqual(1000000000000000, Evaluate("ROUND(A1,0)", 1000000000000005).GetNumber());
    }

    [Test]
    public void Comparison_does_not_round_a_number_near_the_limits()
    {
        // The repository DnaCalc gives this rule for Excel 16.0. It has no file with the recorded results.
        Assert.AreEqual(false, Evaluate("A1=B1", double.MaxValue, Math.BitDecrement(double.MaxValue)).GetBoolean());
        Assert.AreEqual(false, Evaluate("A1=B1", 1E-310, 1.1E-310).GetBoolean());

        // Only the second number has the limit 2^1023.
        var limit = Math.ScaleB(1, 1023);
        Assert.AreEqual(true, Evaluate("A1=B1", limit, Math.BitDecrement(limit)).GetBoolean());
        Assert.AreEqual(false, Evaluate("A1=B1", Math.BitDecrement(limit), limit).GetBoolean());
    }

    [Test]
    public void Criterion_rounds_a_number_near_the_largest_number()
    {
        var limit = Math.ScaleB(1, 1023);
        Assert.AreEqual(2, Evaluate("COUNTIF(A1:B1,A1)", 1.5E308, Math.BitIncrement(1.5E308)).GetNumber());
        Assert.AreEqual(3, Evaluate("COUNTIF(A1:C1,B1)", Math.BitDecrement(limit), limit, Math.BitIncrement(limit)).GetNumber());
        Assert.AreEqual(1, Evaluate("COUNTIF(A1:C1,A1)", 1.5E308, 0, -1.5E308).GetNumber());
    }

    [Test]
    public void Comparison_ignores_the_last_zero_of_16_digits()
    {
        // The first number has 15 digits and the second number has 16 digits. The operators read only these numbers in this way.
        var number = Math.ScaleB(1, -485);
        Assert.AreEqual(true, Evaluate("A1=B1", number, Math.BitDecrement(number)).GetBoolean());
    }

    // Each number has at most 15 digits, so the conversion of its digits gives the number again.
    [Test]
    public void Digits_of_short_number_do_not_change([Values(1E-300, 1.23E-5, 0.1, 0.5, 1, 9.99999999999999, 65535.5, 65536, 1E15, 1.5E300)] double number)
    {
        Assert.AreEqual(number, SignificantDigits.Read(number).ToDouble());
        Assert.AreEqual(-number, SignificantDigits.Read(-number).ToDouble());
        Assert.AreEqual(number, SignificantDigits.ReadDirected(number, out var longNumber).ToDouble());
        Assert.IsNaN(longNumber);
    }

    [Test]
    public void Product_of_registers_can_carry_into_the_next_exponent()
    {
        // The exact product is 2^64 - 2^-64. The nearest number with 64 bits is 2^64.
        var almostOne = new RegisterNumber(ulong.MaxValue, -64);
        Assert.AreEqual(10, almostOne.MultiplyByPowerOf10(1).ToDouble());
        Assert.AreEqual(1, RegisterNumber.From(1UL).MultiplyByPowerOf10(0).ToDouble());
        Assert.AreEqual(double.PositiveInfinity, RegisterNumber.From(1UL).MultiplyByPowerOf10(400).ToDouble());
    }

    private static XLCellValue Evaluate(string formula, params double[] numbers)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        for (var column = 0; column < numbers.Length; column++)
            ws.Cell(1, column + 1).Value = numbers[column];

        return ws.Evaluate(formula);
    }
}
