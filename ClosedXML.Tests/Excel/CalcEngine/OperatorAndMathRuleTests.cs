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
    // 2024-05-15 is a Wednesday, and 9999-12-31 is a Friday.
    [TestCase("WORKDAY(DATE(2024,5,15),-0.2)-DATE(2024,5,14)", 0)]
    [TestCase("WORKDAY(DATE(2024,5,15),-1.2)-DATE(2024,5,13)", 0)]
    [TestCase("WORKDAY(DATE(2024,5,15),1.8)-DATE(2024,5,16)", 0)]
    [TestCase("WORKDAY(DATE(2024,5,15),0.8)-DATE(2024,5,15)", 0)]
    [TestCase("WORKDAY.INTL(DATE(2024,5,15),-1.2,1)-DATE(2024,5,13)", 0)]
    [TestCase("WORKDAY(2958465.5,-1)", 2958464)]
    [TestCase("WORKDAY(2958465.5,0)", 2958465)]
    [TestCase("WORKDAY.INTL(2958465.5,-1,1)", 2958464)]
    [TestCase("WORKDAY(2958466,-1)", XLError.NumberInvalid)]
    public void Workday_rounds_days_down(string formula, object expected)
    {
        Assert.AreEqual(expected, XLWorkbook.EvaluateExpr(formula));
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
