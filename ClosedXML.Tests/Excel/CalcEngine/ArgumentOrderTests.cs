using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

/// <summary>
/// The order in which a function reads and checks its arguments. The expected values are recorded results of Excel.
/// </summary>
[TestFixture]
[SetCulture("en-US")]
public class ArgumentOrderTests
{
    [TestCase("PRICE(-3,A4,0.05,0.06,100,2,0)", "#NUM!")]
    [TestCase("PRICE(-3,46000,A4,0.06,100,2,0)", "#NUM!")]
    [TestCase("PRICE(A3,46000,0.05,0.06,100,2,A4)", "#DIV/0!")]
    [TestCase("PRICE(\"x\",46000,0.05,0.06,100,2,A4)", "#DIV/0!")]
    [TestCase("YIELD(-3,A4,0.05,95,100,2,0)", "#NUM!")]
    [TestCase("YIELD(-3,46000,A4,95,100,2,0)", "#NUM!")]
    [TestCase("YIELD(A3,46000,0.05,95,100,2,A4)", "#DIV/0!")]
    [TestCase("YIELD(\"x\",46000,0.05,95,100,2,A4)", "#DIV/0!")]
    [TestCase("PRICEMAT(-3,A4,44900,0.05,0.06,0)", "#NUM!")]
    [TestCase("PRICEMAT(-3,46000,A4,0.05,0.06,0)", "#NUM!")]
    [TestCase("PRICEMAT(A3,46000,44900,0.05,0.06,A4)", "#DIV/0!")]
    [TestCase("PRICEMAT(\"x\",46000,44900,0.05,0.06,A4)", "#DIV/0!")]
    [TestCase("YIELDMAT(-3,A4,44900,0.05,95,0)", "#NUM!")]
    [TestCase("YIELDMAT(-3,46000,A4,0.05,95,0)", "#NUM!")]
    [TestCase("YIELDMAT(A3,46000,44900,0.05,95,A4)", "#DIV/0!")]
    [TestCase("YIELDMAT(\"x\",46000,44900,0.05,95,A4)", "#DIV/0!")]
    [TestCase("YIELDDISC(-3,A4,95,100,0)", "#NUM!")]
    [TestCase("YIELDDISC(-3,45300,A4,100,0)", "#NUM!")]
    [TestCase("YIELDDISC(A3,45300,95,100,A4)", "#DIV/0!")]
    [TestCase("YIELDDISC(\"x\",45300,95,100,A4)", "#DIV/0!")]
    [TestCase("DISC(-3,A4,95,100,0)", "#NUM!")]
    [TestCase("DISC(-3,45300,A4,100,0)", "#NUM!")]
    [TestCase("DISC(A3,45300,95,100,A4)", "#DIV/0!")]
    [TestCase("DISC(\"x\",45300,95,100,A4)", "#DIV/0!")]
    [TestCase("INTRATE(-3,A4,95,100,0)", "#NUM!")]
    [TestCase("INTRATE(-3,45300,A4,100,0)", "#NUM!")]
    [TestCase("INTRATE(A3,45300,95,100,A4)", "#DIV/0!")]
    [TestCase("INTRATE(\"x\",45300,95,100,A4)", "#DIV/0!")]
    [TestCase("RECEIVED(-3,A4,95,0.05,0)", "#NUM!")]
    [TestCase("RECEIVED(-3,45300,A4,0.05,0)", "#NUM!")]
    [TestCase("RECEIVED(A3,45300,95,0.05,A4)", "#DIV/0!")]
    [TestCase("RECEIVED(\"x\",45300,95,0.05,A4)", "#DIV/0!")]
    [TestCase("PRICEDISC(-3,A4,0.05,100,0)", "#NUM!")]
    [TestCase("PRICEDISC(-3,45300,A4,100,0)", "#NUM!")]
    [TestCase("PRICEDISC(A3,45300,0.05,100,A4)", "#DIV/0!")]
    [TestCase("PRICEDISC(\"x\",45300,0.05,100,A4)", "#DIV/0!")]
    [TestCase("DURATION(-3,A4,0.05,0.06,2,0)", "#NUM!")]
    [TestCase("DURATION(-3,46000,A4,0.06,2,0)", "#NUM!")]
    [TestCase("MDURATION(-3,A4,0.05,0.06,2,0)", "#NUM!")]
    [TestCase("MDURATION(-3,46000,A4,0.06,2,0)", "#NUM!")]
    [TestCase("ACCRINT(-3,A4,45100,0.05,1000,2,0,TRUE)", "#NUM!")]
    [TestCase("ACCRINT(-3,45180,A4,0.05,1000,2,0,TRUE)", "#NUM!")]
    [TestCase("ACCRINTM(-3,A4,0.05,1000,0)", "#NUM!")]
    [TestCase("ACCRINTM(-3,45100,A4,1000,0)", "#NUM!")]
    [TestCase("COUPDAYBS(-3,A4,2,0)", "#NUM!")]
    [TestCase("COUPDAYBS(-3,46000,A4,0)", "#NUM!")]
    [TestCase("COUPNUM(-3,A4,2,0)", "#NUM!")]
    [TestCase("COUPNUM(-3,46000,A4,0)", "#NUM!")]
    [TestCase("ODDFPRICE(-3,A4,44900,45100,0.05,0.06,100,2,0)", "#NUM!")]
    [TestCase("ODDFPRICE(-3,46000,A4,45100,0.05,0.06,100,2,0)", "#NUM!")]
    [TestCase("ODDFYIELD(-3,A4,44900,45100,0.05,95,100,2,0)", "#NUM!")]
    [TestCase("ODDFYIELD(-3,46000,A4,45100,0.05,95,100,2,0)", "#NUM!")]
    [TestCase("ODDLPRICE(-3,A4,44900,0.05,0.06,100,2,0)", "#NUM!")]
    [TestCase("ODDLPRICE(-3,45100,A4,0.05,0.06,100,2,0)", "#NUM!")]
    [TestCase("ODDLYIELD(-3,A4,44900,0.05,95,100,2,0)", "#NUM!")]
    [TestCase("ODDLYIELD(-3,45100,A4,0.05,95,100,2,0)", "#NUM!")]
    [TestCase("TBILLEQ(-3,A4,0.05)", "#NUM!")]
    [TestCase("TBILLEQ(-3,45100,A4)", "#NUM!")]
    [TestCase("TBILLPRICE(-3,A4,0.05)", "#NUM!")]
    [TestCase("TBILLPRICE(-3,45100,A4)", "#NUM!")]
    [TestCase("AMORLINC(-3,45000,45100,100,1,0.15,A4)", "#NUM!")]
    [TestCase("AMORLINC(1000,-3,A4,100,1,0.15,1)", "#NUM!")]
    [TestCase("AMORDEGRC(-3,45000,45100,100,1,0.15,A4)", "#NUM!")]
    [TestCase("AMORDEGRC(1000,-3,A4,100,1,0.15,1)", "#NUM!")]
    [TestCase("EDATE(-3,A4)", "#NUM!")]
    [TestCase("EOMONTH(-3,A4)", "#NUM!")]
    [TestCase("WEEKNUM(-3,A4)", "#NUM!")]
    [TestCase("YEARFRAC(-3,A4,1)", "#NUM!")]
    [TestCase("YEARFRAC(A3,45100,A4)", "#DIV/0!")]
    [TestCase("YEARFRAC(\"x\",45100,A4)", "#DIV/0!")]
    [TestCase("YEARFRAC(A4,45100,\"x\")", "#VALUE!")]
    [TestCase("WORKDAY.INTL(45000,5,-3,A4)", "#DIV/0!")]
    [TestCase("WORKDAY.INTL(A3,5,A4,45003)", "#N/A")]
    [TestCase("WORKDAY.INTL(\"x\",5,A4,45003)", "#VALUE!")]
    [TestCase("WORKDAY.INTL(A4,5,\"x\",45003)", "#DIV/0!")]
    [TestCase("GCD(-3,A4)", "#DIV/0!")]
    [TestCase("LCM(-3,A4)", "#DIV/0!")]
    [TestCase("COMPLEX(A3,2,A4)", "#DIV/0!")]
    [TestCase("COMPLEX(\"x\",2,A4)", "#DIV/0!")]
    [TestCase("XNPV(-3,A4,{45000;45365})", "#DIV/0!")]
    [TestCase("XNPV(-3,{-100;110},A4)", "#DIV/0!")]
    [TestCase("CHOOSECOLS(G1:G3,-3,A4)", "#DIV/0!")]
    [TestCase("SORT(G1:G3,-3,A4,FALSE)", "#DIV/0!")]
    [TestCase("SORT(G1:G3,\"x\",A4,FALSE)", "#DIV/0!")]
    [TestCase("SORT(G1:G3,A3,1,A4)", "#N/A")]
    [TestCase("SORT(G1:G3,1,A3,A4)", "#N/A")]
    [TestCase("SUBTOTAL(99,IF(TRUE,NA()))", "#N/A")]
    [TestCase("SUBTOTAL(99,IF(TRUE,1/0))", "#DIV/0!")]
    [TestCase("SUBTOTAL(9,IF(TRUE,5))", "#VALUE!")]
    [TestCase("SUBTOTAL(\"200%\",IF(TRUE,5))", "#VALUE!")]
    [TestCase("AGGREGATE(14,4,A3,A4)", "#VALUE!")]
    [TestCase("AGGREGATE(14,4,A4,\"x\")", "#VALUE!")]
    [TestCase("AGGREGATE(99,0,IF(TRUE,NA()))", "#N/A")]
    [TestCase("AGGREGATE(9,9,IF(TRUE,NA()))", "#N/A")]
    [TestCase("TREND(G1:G3,A3,5,A4)", "#REF!")]
    [TestCase("GROWTH(G1:G3,A3,5,A4)", "#REF!")]
    [TestCase("LINEST(G1:G3,A3,A4,FALSE)", "#REF!")]
    [TestCase("LINEST(G1:G3,A3,TRUE,A4)", "#REF!")]
    [TestCase("LOGEST(G1:G3,A3,A4,FALSE)", "#REF!")]
    [TestCase("LOGEST(G1:G3,A3,TRUE,A4)", "#REF!")]
    [TestCase("PERCENTOF(A4,\"x\")", "#VALUE!")]
    [TestCase("MULTINOMIAL(Z8)", "#VALUE!")]
    [TestCase("MULTINOMIAL(Z8,Z9)", "#VALUE!")]
    [TestCase("TEXTBEFORE(\"abc\",\"b\",1,-3,A4,\"z\")", "#DIV/0!")]
    [TestCase("TEXTAFTER(\"abc\",\"b\",1,-3,A4,\"z\")", "#DIV/0!")]
    [TestCase("IRR(H1:H3,1E+300)", "#VALUE!")]
    [TestCase("IRR(H1:H3,-2)", "#VALUE!")]
    [TestCase("IRR(\"x\",0.1)", "#NUM!")]
    // No result is recorded for the last cases.
    [TestCase("AGGREGATE(14,4,#N/A,A4)", "#N/A")]
    [TestCase("PERCENTOF(#N/A,A4)", "#N/A")]
    [TestCase("COMPLEX(\"x\",2,#N/A)", "#N/A")]
    [Issue("336")]
    public void First_invalid_argument_in_the_order_of_Excel_gives_the_error(string formula, string expected)
    {
        AssertResult(formula, expected);
    }

    [TestCase("COUPDAYBS(1,1,#REF!)", "#NUM!")]
    [TestCase("COUPNUM(2,1,#N/A,#DIV/0!)", "#NUM!")]
    [TestCase("WORKDAY(2958465,1,#N/A)", "#NUM!")]
    [TestCase("WORKDAY(61,-100,#N/A)", "#NUM!")]
    [TestCase("WORKDAY(45000,-0.5,#N/A)", "#N/A")]
    [TestCase("WORKDAY.INTL(1,1,#REF!)", "#NUM!")]
    [TestCase("NETWORKDAYS.INTL(1,1,#REF!)", "#VALUE!")]
    [TestCase("WORKDAY.INTL(45000,5,99,#N/A)", "#N/A")]
    [TestCase("WORKDAY.INTL(45000,5,99,\"abc\")", "#VALUE!")]
    [TestCase("WORKDAY.INTL(45000,5,99,{#N/A})", "#NUM!")]
    [TestCase("WORKDAY.INTL(45000,5,99,-1)", "#NUM!")]
    [TestCase("WORKDAY.INTL(45000,5,\"1111111\")", "#VALUE!")]
    [Issue("336")]
    public void Function_stops_at_a_date_that_is_not_valid(string formula, string expected)
    {
        AssertResult(formula, expected);
    }

    [TestCase("LINEST({1;2;3},{1;2},\"x\",#N/A)", "#VALUE!")]
    [TestCase("LINEST(,#N/A)", "#VALUE!")]
    [TestCase("LINEST({1;2;3},{1;2},#N/A)", "#N/A")]
    [TestCase("LINEST({1;2},{1;2;3},A3)", "#REF!")]
    [TestCase("LINEST((G1,G2))", "#REF!")]
    [TestCase("LINEST(A4,{1,2;3,4})", "#REF!")]
    [TestCase("LINEST(A4,{1;2;3})", "#VALUE!")]
    [TestCase("LINEST(SEQUENCE(66),SEQUENCE(66,65),B1)", "#VALUE!")]
    [TestCase("LINEST(SEQUENCE(66),SEQUENCE(66,65))", "#REF!")]
    [TestCase("TREND({1;2;3},{1;2;3},(G1,G2))", "#REF!")]
    [TestCase("TREND({1;2;3},{1;2;3},{\"x\"})", "#VALUE!")]
    [TestCase("GROWTH({-1;2;3},{1;2;3},(G1,G2))", "#NUM!")]
    [TestCase("LOGEST({1;2;3},{1;\"b\";3})", "#VALUE!")]
    [TestCase("LOGEST({0;\"b\";3},{1;2;3})", "#NUM!")]
    [TestCase("LOGEST({1;\"b\";0},{1;2;3})", "#VALUE!")]
    [Issue("336")]
    public void Regression_compares_the_sizes_before_it_checks_the_cells(string formula, string expected)
    {
        AssertResult(formula, expected);
    }

    [TestCase("SORT({1;2},{1,#N/A})", "#VALUE!")]
    [TestCase("SORT({1;2},1,{#N/A,1})", "#VALUE!")]
    [TestCase("SORT({1;2},{1,1})", "#VALUE!")]
    [TestCase("TEXTBEFORE(\"a-b\",{\"-\",#N/A},1/0)", "#DIV/0!")]
    [TestCase("TEXTBEFORE(\"a-b\",{\"-\",#N/A},1)", "#N/A")]
    [TestCase("TEXTBEFORE(\"a-b\",\"-\",1,2,#NULL!)", "#NULL!")]
    [Issue("336")]
    public void Error_in_a_list_comes_after_the_error_of_an_argument(string formula, string expected)
    {
        AssertResult(formula, expected);
    }

    [TestCase("MULTINOMIAL(Z8:Z9)", 1)]
    [TestCase("MULTINOMIAL(Z8,2)", 1)]
    [TestCase("GCD(12,18)", 6)]
    [TestCase("LCM(4,6)", 12)]
    [TestCase("PERCENTOF(1,4)", 0.25)]
    [TestCase("XNPV(0.1,-100,45000)", -100)]
    [TestCase("WORKDAY(45000,0.5,#N/A)", 45000)]
    [TestCase("COUNT(LINEST(SEQUENCE(66),SEQUENCE(66,64)))", 65)]
    [TestCase("SUM(LINEST({2;4;6}))", 2)]
    [Issue("336")]
    public void Valid_arguments_keep_the_result(string formula, double expected)
    {
        using var wb = CreateWorkbook();
        Assert.That(wb.Worksheet(1).Evaluate(formula).GetNumber(), Is.EqualTo(expected).Within(1E-9));
    }

    private static void AssertResult(string formula, string expected)
    {
        using var wb = CreateWorkbook();
        Assert.That(wb.Worksheet(1).Evaluate(formula).ToString(), Is.EqualTo(expected));
    }

    private static XLWorkbook CreateWorkbook()
    {
        var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A3").Value = XLError.NoValueAvailable;
        ws.Cell("A4").Value = XLError.DivisionByZero;
        ws.Cell("B1").Value = "x";
        ws.Cell("G1").InsertData(new[] { 1, 2, 3 });
        ws.Cell("H1").Value = 1;
        ws.Cell("H2").Value = XLError.NoValueAvailable;
        ws.Cell("H3").Value = 3;
        return wb;
    }
}
