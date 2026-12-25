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
