using System;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

/// <summary>
/// Tests for the limits and for the rounding of operators and of functions. The results of Excel 365 are the source of the
/// rules.
/// </summary>
[TestFixture]
[Issue("20")]
[SetCulture("en-US")]
public class OperatorAndMathRuleTests
{
    [TestCase("(-125)^(1/3)", -5)]
    [TestCase("(-125)^(-1/3)", -0.2)]
    [TestCase("(-125)^0.333333333333333", -5)]
    [TestCase("(-243)^(1/5)", -3)]
    [TestCase("POWER(-125,1/3)", -5)]
    [TestCase("POWER(-243,1/5)", -3)]
    [TestCase("(-5)^3", -125)]
    public void Negative_number_has_odd_root(string formula, double expected)
    {
        Assert.AreEqual(expected, (double)XLWorkbook.EvaluateExpr(formula), 1E-13);
    }

    [TestCase("(-16)^(1/4)")]
    [TestCase("(-125)^(2/3)")]
    [TestCase("(-125)^0.33333333")]
    [TestCase("(-125)^1.5")]
    [TestCase("(-125)^1E-310")]
    [TestCase("POWER(-16,1/4)")]
    [TestCase("POWER(-125,2/3)")]
    public void Negative_number_has_no_other_root(string formula)
    {
        Assert.AreEqual(XLError.NumberInvalid, XLWorkbook.EvaluateExpr(formula));
    }

    /// <summary>
    /// Excel calculates a whole power with repeated squares, a different power with a logarithm, and a negative power as a
    /// reciprocal. The rounding errors of these steps are in the result.
    /// </summary>
    [TestCase("1.0001^1000", 1.105165392603197)]
    [TestCase("(1-2^-30)^(2^31)", 0.13533528122258104)]
    [TestCase("(1-2^-30)^(2^32)", 0.018315638854618645)]
    [TestCase("1E300^(1/3)/1E100", 0.9999999999999826)]
    [TestCase("1E-300^(1/3)*1E100", 1.0000000000000173)]
    [TestCase("POWER(-1E300,1/3)/1E100", -0.9999999999999826)]
    [TestCase("8^(1/3)", 1.9999999999999998)]
    [TestCase("8^(-1/3)", 0.5000000000000001)]
    [TestCase("9^0.5", 3)]
    [TestCase("10^300", 1E300)]
    [TestCase("10^-3", 0.001)]
    [TestCase("5^0", 1)]
    [TestCase("0^3", 0)]
    [Issue("339")]
    public void Power_has_rounding_errors_of_excel(string formula, double expected)
    {
        // The last digit of a logarithm can be different on another platform.
        Assert.That((double)XLWorkbook.EvaluateExpr(formula), Is.EqualTo(expected).Within(4E-14).Percent);
    }

    [TestCase("(1E-200)^-2")]
    [TestCase("(1E-160)^-2")]
    [TestCase("POWER(0,-1)")]
    [TestCase("MOD(1,EXP(-720))")]
    [Issue("339")]
    public void Reciprocal_of_too_small_number_is_a_division_by_zero(string formula)
    {
        Assert.AreEqual(XLError.DivisionByZero, XLWorkbook.EvaluateExpr(formula));
    }

    /// <summary>
    /// A product, a quotient and a power below 2.2250738585072014E-308 are zero. A sum, a difference, a number with a different
    /// sign and a power that uses a logarithm stay. The text of such a number has too few digits, so the formulas multiply it.
    /// </summary>
    [TestCase("1E-300*1E-10*1E200", 0)]
    [TestCase("1E-300/1E10*1E200", 0)]
    [TestCase("(1E-307)%*1E200", 0)]
    [TestCase("0.5^1023*1E200", 0)]
    [TestCase("2^-1023*1E200", 0)]
    [TestCase("2^-1060.5*1E200", 0)]
    [TestCase("(2^-530)^2.0000001*2^600*2^474", 16382.798)]
    [TestCase("(2^-354)^3*1E200", 0)]
    [TestCase("POWER(2^-530,2)*1E200", 0)]
    [TestCase("PRODUCT(1E-300,1E-10)*1E200", 0)]
    [TestCase("AVERAGE(EXP(-720),EXP(-720))*1E200", 0)]
    [TestCase("SERIESSUM(2^-530,2,0,{1})*1E200", 0)]
    [TestCase("SUMPRODUCT({1E-200},{1E-110},{1E180})", 0)]
    [TestCase("SUMPRODUCT({1E180},{1E-200},{1E-110})*1E130", 1)]
    [TestCase("SUM(MMULT({1.5E-154,1.5E-154},{1.1E-154;1.1E-154}))*1E200", 0)]
    [TestCase("SUMSQ(1.3E-154,1.3E-154)*1E200", 0)]
    [TestCase("SUMXMY2({1.3E-154,1.3E-154},{0,0})*1E200", 0)]
    [TestCase("DEVSQ(1.3E-154,-1.3E-154)*1E200", 0)]
    [TestCase("PHI(38.5)*1E200", 0)]
    [TestCase("BESSELK(710,0)*1E200", 0)]
    [TestCase("EXP(-720)*1E300*1E13", 2.032230802418358)]
    [TestCase("(EXP(-720)+EXP(-720))*1E300*1E13", 4.064461604836716)]
    [TestCase("(0-EXP(-720))*1E300*1E13", -2.032230802418358)]
    [TestCase("PRODUCT(EXP(-720))*1E300*1E13", 2.032230802418358)]
    [Issue("339")]
    public void Too_small_product_is_zero(string formula, double expected)
    {
        Assert.AreEqual(expected, (double)XLWorkbook.EvaluateExpr(formula), Math.Max(1E-10, expected * 1E-4));
    }

    /// <summary>
    /// A logical test and <c>SIGN</c> read a positive number below 2^-1026 as zero. The comparison operators do not.
    /// </summary>
    [TestCase("IF(EXP(-720),1,0)", 0)]
    [TestCase("IF(0-EXP(-720),1,0)", 1)]
    [TestCase("IF(NOT(EXP(-720)),1,0)", 1)]
    [TestCase("IF(EXP(-720)>0,1,0)", 1)]
    [TestCase("SIGN(EXP(-720))", 0)]
    [TestCase("SIGN(0-EXP(-720))", -1)]
    [TestCase("SIGN(2^-1022*(1+2^-4)-2^-1022)", 1)]
    [Issue("339")]
    public void Very_small_positive_number_is_false(string formula, double expected)
    {
        Assert.AreEqual(expected, XLWorkbook.EvaluateExpr(formula));
    }

    [TestCase("MOD(5E-308,3E-308)")]
    [TestCase("MOD(EXP(-720),1)")]
    [Issue("339")]
    public void Too_small_remainder_is_an_error(string formula)
    {
        Assert.AreEqual(XLError.NumberInvalid, XLWorkbook.EvaluateExpr(formula));
    }

    [TestCase("(10^15+5)=(10^15+10)", true)]
    [TestCase("-(10^15+5)=-(10^15+10)", true)]
    [TestCase("(10^15+5)=10^15", false)]
    [TestCase("(10^15+4)=10^15", true)]
    [TestCase("(10^15+5)>10^15", true)]
    [Issue("339")]
    public void Comparison_rounds_half_up_at_15_digits(string formula, bool expected)
    {
        Assert.AreEqual(expected, XLWorkbook.EvaluateExpr(formula));
    }

    [TestCase("ATANH(1E-8)", 1E-8)]
    [TestCase("ATANH(-0.00007)", -7.000000011433333E-05)]
    [TestCase("ATANH(0.0001028)", 0.00010280000036212466)]
    [TestCase("ATANH(0.0001029)", 0.00010290000036315035)]
    [TestCase("ACOTH(1E100)", 1E-100)]
    [TestCase("ACOTH(-12345.678)", -8.10000068191476E-05)]
    [TestCase("ACOTH(1.0001)", 4.951768775643139)]
    [TestCase("CONVERT(1,\"pc\",\"m\")", 3.0856775812815532E16)]
    [Issue("339")]
    public void Result_has_digits_of_excel(string formula, double expected)
    {
        Assert.That((double)XLWorkbook.EvaluateExpr(formula), Is.EqualTo(expected).Within(1E-13).Percent);
    }

    // ERROR.TYPE is 3 for #VALUE!, 6 for #NUM! and 7 for #N/A.
    [TestCase("SUM(ERROR.TYPE(COLUMN(IF({1,1}=1,{#N/A,2}))))", 10)]
    [TestCase("SUM(ERROR.TYPE(ROW(IF({1;1}=1,SQRT({-4;4})))))", 9)]
    [TestCase("SUM(ERROR.TYPE(ROW(IF({1;0}=1,{5;6},NA()))))", 10)]
    [TestCase("SUM(ERROR.TYPE(COLUMN(IF(A1:B1<>\"x\",A1:B1))))", 5)]
    public void Row_and_column_keep_errors_of_array(string formula, double expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").FormulaA1 = "1/0";
        ws.Cell("B1").Value = 5;
        ws.Cell("C1").SetDynamicFormulaA1(formula);
        Assert.AreEqual(expected, ws.Cell("C1").Value);
    }

    [Test]
    public void Column_of_array_uses_changed_cell()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").FormulaA1 = "1/0";
        ws.Cell("B1").Value = 5;
        ws.Cell("C1").SetDynamicFormulaA1("SUM(ERROR.TYPE(COLUMN(IF(A1:B1<>\"x\",A1:B1))))");
        Assert.AreEqual(5, ws.Cell("C1").Value);

        ws.Cell("A1").Value = 4;
        Assert.AreEqual(6, ws.Cell("C1").Value);
    }

    [TestCase("MROUND(0.235,0.01)", 0.24)]
    [TestCase("MROUND(-0.235,-0.01)", -0.24)]
    [TestCase("MROUND(3.5-2^-48,1)", 4)]
    [TestCase("MROUND(3.5-2^-47,1)", 3)]
    [TestCase("MROUND(3.5,1)", 4)]
    [TestCase("MROUND(-3.5,-1)", -4)]
    [TestCase("MROUND(3.4,1)", 3)]
    [TestCase("MROUND(7,3)", 6)]
    [TestCase("MROUND(1E300,3)", 1E300)]
    public void Mround_rounds_up_from_nearly_half(string formula, double expected)
    {
        Assert.AreEqual(expected, XLWorkbook.EvaluateExpr(formula));
    }

    [TestCase("SIN")]
    [TestCase("COS")]
    [TestCase("TAN")]
    [TestCase("SEC")]
    [TestCase("CSC")]
    [TestCase("COT")]
    public void Trigonometric_function_has_largest_angle(string function)
    {
        Assert.AreEqual(XLError.NumberInvalid, XLWorkbook.EvaluateExpr($"{function}(2^27)"));
        Assert.AreEqual(XLError.NumberInvalid, XLWorkbook.EvaluateExpr($"{function}(-(2^27))"));
        Assert.IsTrue(XLWorkbook.EvaluateExpr($"{function}(2^27-1)").IsNumber);
    }

    [TestCase("MOD(1125900000000,1)", XLError.NumberInvalid)]
    [TestCase("MOD(-3E12,2)", XLError.NumberInvalid)]
    [TestCase("MOD(3,1E-12)", XLError.NumberInvalid)]
    [TestCase("MOD(1125899999999,1)", 0)]
    [TestCase("MOD(2251799999999,2)", 1)]
    [TestCase("MOD(1,0)", XLError.DivisionByZero)]
    public void Mod_has_largest_quotient(string formula, object expected)
    {
        Assert.AreEqual(expected, XLWorkbook.EvaluateExpr(formula));
    }

    // The rate of a life of 4.5 is 0.401, of 1.5 is 0.785 and of 0.5 is 0.99.
    [TestCase("DB(10000,1000,4.5,1.9)", 4010)]
    [TestCase("DB(10000,1000,4.5,2.9)", 2401.99)]
    [TestCase("DB(10000,1000,4.5,0.5)", 4010)]
    [TestCase("DB(10000,1000,1.5,2,6)", 2384.4375)]
    [TestCase("DB(10000,1000,0.5,1,3)", 5587.3125)]
    [TestCase("DB(10000,1000,0.5,0.5)", 9900)]
    public void Fixed_declining_balance_uses_whole_periods(string formula, double expected)
    {
        Assert.AreEqual(expected, (double)XLWorkbook.EvaluateExpr(formula), 1E-9);
    }

    [TestCase("DB(10000,1000,1.5,2)")]
    [TestCase("DB(10000,1000,0.5,1)")]
    [TestCase("DB(10000,1000,1.5,3,6)")]
    [TestCase("DB(10000,1000,5,0)")]
    public void Fixed_declining_balance_refuses_period_after_life(string formula)
    {
        Assert.AreEqual(XLError.NumberInvalid, XLWorkbook.EvaluateExpr(formula));
    }

    // 2024-05-15 is a Wednesday, and 9999-12-31 is a Friday.
    [TestCase("WORKDAY(DATE(2024,5,15),-0.2)-DATE(2024,5,14)", 0)]
    [TestCase("WORKDAY(DATE(2024,5,15),-1.2)-DATE(2024,5,13)", 0)]
    [TestCase("WORKDAY(DATE(2024,5,15),1.8)-DATE(2024,5,16)", 0)]
    [TestCase("WORKDAY(DATE(2024,5,15),0.8)-DATE(2024,5,15)", 0)]
    [TestCase("WORKDAY(DATE(2024,5,15),1.99999995)-DATE(2024,5,16)", 0)] // This is not nearly 2
    // The error of a binary fraction is not a part of a day.
    [TestCase("WORKDAY(DATE(2024,5,15),-(0.1+0.2)*10)-DATE(2024,5,10)", 0)]
    [TestCase("WORKDAY.INTL(DATE(2024,5,15),-(0.1+0.2)*10,1)-DATE(2024,5,10)", 0)]
    [TestCase("DB(100000,10000,8,0.7/0.1)-DB(100000,10000,8,7)", 0)]
    [TestCase("DB(100000,10000,0.7/0.1,7)-DB(100000,10000,7,7)", 0)]
    [TestCase("WORKDAY.INTL(DATE(2024,5,15),-1.2,1)-DATE(2024,5,13)", 0)]
    [TestCase("WORKDAY(2958465.5,-1)", 2958464)]
    [TestCase("WORKDAY(2958465.5,0)", 2958465)]
    [TestCase("WORKDAY.INTL(2958465.5,-1,1)", 2958464)]
    [TestCase("WORKDAY(2958466,-1)", XLError.NumberInvalid)]
    public void Workday_rounds_days_down(string formula, object expected)
    {
        Assert.AreEqual(expected, XLWorkbook.EvaluateExpr(formula));
    }

    [TestCase("B1:B4", "1|1|3")]
    [TestCase("B2", "0|5")]
    [TestCase("{4,#N/A,8}", "2|2|1")]
    [TestCase("{#N/A}", "0|5")]
    [TestCase("1/0", "#DIV/0!")]
    [TestCase("\"x\"", "#VALUE!")]
    public void Frequency_ignores_errors_of_bins(string bins, string expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new[] { 2, 4, 6, 8, 10 });
        ws.Cell("B1").Value = 3;
        ws.Cell("B2").FormulaA1 = "1/0";
        ws.Cell("B3").FormulaA1 = "NA()";
        ws.Cell("B4").Value = 5;
        ws.Cell("D1").SetDynamicFormulaA1($"TRANSPOSE(FREQUENCY(A1:A5,{bins}))");
        ws.RecalculateAllFormulas();
        Assert.AreEqual(expected, SpilledText.Get(ws, "D1").Split(';')[0]);
    }

    [Test]
    public void Frequency_gives_error_of_data()
    {
        Assert.AreEqual(XLError.NoValueAvailable, XLWorkbook.EvaluateExpr("FREQUENCY({1,#N/A},{2})"));
    }

    [TestCase("LEN(REPT(\"a\",32760)&REPT(\"b\",20))", 32767)]
    [TestCase("RIGHT(REPT(\"a\",32760)&\"bcdefghij\")", "h")]
    [TestCase("LEN(REPT(\"a\",32767)&\"b\")", 32767)]
    [TestCase("LEN(REPT(\"a\",32767)&\"b\"&\"c\")", 32767)]
    [TestCase("LEN(CONCATENATE(REPT(\"a\",32760),REPT(\"b\",20),\"c\"))", 32767)]
    [TestCase("RIGHT(CONCATENATE(REPT(\"a\",32760),\"bcdefgh\",\"i\"))", "h")]
    [TestCase("LEN(CONCATENATE(REPT(\"a\",32760),REPT(\"b\",7)))", 32767)]
    // The limit does not divide a character above U+FFFF.
    [TestCase("LEN(REPT(\"a\",32766)&UNICHAR(128512))", 32766)]
    [TestCase("LEN(REPT(\"a\",32765)&UNICHAR(128512))", 32767)]
    [TestCase("LEN(CONCATENATE(REPT(\"a\",32766),UNICHAR(128512)))", 32766)]
    public void Joined_text_ends_at_limit_of_cell(string formula, object expected)
    {
        Assert.AreEqual(expected, XLWorkbook.EvaluateExpr(formula));
    }
}
