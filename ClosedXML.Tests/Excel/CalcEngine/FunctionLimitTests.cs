using System.Globalization;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

/// <summary>
/// Results at the limits of the arguments. The rules come from recorded results of Excel 365. Some of them differ from its
/// documentation. The expected values are calculated with these rules, so Excel did not confirm each value.
/// </summary>
[TestFixture]
public class FunctionLimitTests
{
    // The search divides an interval in half, so the result is not the exact root.
    [TestCase("XIRR({-1,1},{1,366},0.25)", 3.725290298461914e-09)]
    [TestCase("XIRR({-1000,600,600},{1,366,731})", 0.13066238760948182)]
    [TestCase("XIRR({-2.5,-4,1.5},{40000,40365,40730},0.1)", 2.98023223876953e-09)] // The interval has no root
    [TestCase("XIRR({-1000,600,600},{1,366,731},1)", 0.13066238537430763)]
    [TestCase("XIRR({1000,-600,-600},{1,366,731})", 0.13066238760948182)]
    [TestCase("XIRR({-100,80},{1,366},0)", -0.19999999741140762)]
    [TestCase("XIRR({-100,80},{1,366},-0.1)", -0.20000000074505808)]
    [TestCase("XIRR({-1000,10},{1,366})", -0.9900000001769513)]
    [Issue("335")]
    public void XIrr_divides_the_interval_as_Excel(string formula, double expected)
    {
        Assert.AreEqual(expected, Evaluate(formula), 1e-15);
    }

    [TestCase("XIRR({-100,80},{1,366},1)")] // A guess of 1 or more has no interval below 0
    [TestCase("XIRR({-100,80},{1,366},1E300)")]
    [TestCase("XIRR({-100,-109,10},{45000,45073,45365},1.5)")] // The fifth root of a negative number is a number
    [TestCase("XIRR({-100,50},{45000,45730},1.5)")] // The square of a negative number is positive
    [TestCase("XIRR({-100,240,1},{1,366,292001},0.75)")] // The growth of the last amount is too large
    [TestCase("XIRR({-100,110},{1,366},-0.2)")] // A negative guess has no interval above 0
    [TestCase("XIRR({-1,1E307},{1,2})")] // The interval grows only 100 times
    [TestCase("XIRR({-1,1.0000001,1E300,-1E300},{1,10000,10000,10000},-0.99999999999)")] // The value is not a number
    [TestCase("XIRR({100,-250,156},{1,366,731})")] // The amounts have no rate
    [Issue("335")]
    public void XIrr_is_an_error_when_the_interval_has_no_rate(string formula)
    {
        Assert.AreEqual(XLError.NumberInvalid, XLWorkbook.EvaluateExpr(formula));
    }

    [Test]
    [Issue("335")]
    public void XIrr_accepts_a_date_before_the_first_date()
    {
        var rate = Evaluate("XIRR({-100,110,-5},{100,465,50},0.1)");

        var sum = -100 + 110 / (1 + rate) - 5 * System.Math.Pow(1 + rate, 50 / 365d);
        Assert.AreEqual(0, sum, 1e-5);
    }

    [Test]
    [Issue("335")]
    public void XIrr_is_almost_zero_for_a_first_amount_of_zero()
    {
        // Excel divides the interval from 0 to the guess, because no net value has a sign opposite to the first amount.
        Assert.AreEqual(3.725290298461914E-09, Evaluate("XIRR({0,-1,3},{44000,44731,45462},1)"), 1E-22);
        Assert.AreEqual(XLError.NumberInvalid, XLWorkbook.EvaluateExpr("XIRR({0,1,-1},{44000,44001,44002},-0.5)"));
    }

    [TestCase("XNPV(0.1,A1:A3,B1:B3)")]
    [TestCase("XNPV(0.1,A2:A4,B2:B4)")]
    [Issue("335")]
    public void Xnpv_ignores_cells_without_a_number_but_not_their_dates(string formula)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = -100;
        ws.Cell("A3").Value = 110;
        ws.Cell("A4").Value = "text";
        ws.Cell("B1").InsertData(new object[] { 1, 200, 366, 400 });

        Assert.AreEqual(XLError.NumberInvalid, ws.Evaluate(formula));
        Assert.AreEqual(0, (double)ws.Evaluate("XNPV(0.1,A1:A3,{1,366})"), 1e-9);
    }

    [TestCase("RATE(1,-500,25000)", -0.98)]
    [TestCase("RATE(5,-300,1000,0,1,0.5)", 0.2567933694, 1e-10)]
    [TestCase("RATE(300,-900,100000,0,0,0.2)", 0.0082303056954, 1e-12)]
    [TestCase("RATE(12,-0.00000001,0.0000001,0,0,0.05)", 0.02922854, 1e-7)] // Small amounts do not end the search
    [TestCase("RATE(12,-1E12,1E13,0,0,0.05)", 0.02922854, 1e-7)] // Large amounts end it when the rate stays the same
    [Issue("335")]
    public void Rate_finds_a_rate_near_the_guess(string formula, double expected, double tolerance = 0)
    {
        Assert.AreEqual(expected, Evaluate(formula), tolerance);
    }

    [TestCase("RATE(0.4,-70,100)")] // A step goes below the rate -1
    [TestCase("RATE(4,-300,1000,0,0,-0.6)")]
    [TestCase("RATE(300,-900,100000,0,0,0.9)")] // The search needs too many steps
    [Issue("335")]
    public void Rate_is_an_error_when_the_search_does_not_reach_a_rate(string formula)
    {
        Assert.AreEqual(XLError.NumberInvalid, XLWorkbook.EvaluateExpr(formula));
    }

    [TestCase("RATE(5,-300,1000,0,0,-1)")]
    [TestCase("RATE(-5,-300,1000,0,0,-1)")] // Excel checks the guess before the other arguments
    [TestCase("RATE(5,-300,1000,0,0,-1E301)")]
    [TestCase("IRR({-100,60,60},-1)")]
    [TestCase("IRR({100,60,60},-3)")]
    [Issue("335")]
    public void Guess_of_minus_one_or_less_is_not_a_value(string formula)
    {
        Assert.AreEqual(XLError.IncompatibleValue, XLWorkbook.EvaluateExpr(formula));
    }

    [TestCase("COUPPCD(10,DATE(1900,5,20),{0},{1})", 0)]
    [TestCase("COUPDAYBS(10,DATE(1900,5,20),{0},{1})", 10)]
    [TestCase("COUPNCD(10,DATE(1900,5,20),{0},{1})", 141, 51)]
    [Issue("335")]
    public void Coupon_period_starts_at_the_first_date_of_Excel(string formula, double expected, double expectedOfQuarter = double.NaN)
    {
        for (var basis = 0; basis <= 4; basis++)
        {
            Assert.AreEqual(expected, Evaluate(Format(1, basis)), Format(1, basis));
            Assert.AreEqual(expected, Evaluate(Format(2, basis)), Format(2, basis));
            Assert.AreEqual(double.IsNaN(expectedOfQuarter) ? expected : expectedOfQuarter, Evaluate(Format(4, basis)), Format(4, basis));
        }

        string Format(int frequency, int basis) => string.Format(CultureInfo.InvariantCulture, formula, frequency, basis);
    }

    [TestCase("COUPNUM({0},DATE(1900,5,20),2)")]
    [TestCase("DURATION({0},DATE(1900,5,20),0.05,0.06,2)")]
    [TestCase("MDURATION({0},DATE(1900,5,20),0.05,0.06,2)")]
    [TestCase("PRICE({0},DATE(1900,5,20),0.05,0.06,100,2)")]
    [TestCase("YIELD({0},DATE(1900,5,20),0.05,97,100,2)")]
    [TestCase("ACCRINT({0},DATE(1900,11,20),DATE(1901,1,20),0.05,1000,2)")]
    [Issue("335")]
    public void Coupon_date_before_1900_is_an_error(string formula)
    {
        Assert.AreEqual(XLError.NumberInvalid, XLWorkbook.EvaluateExpr(string.Format(CultureInfo.InvariantCulture, formula, 0)));
        Assert.AreEqual(XLError.NumberInvalid, XLWorkbook.EvaluateExpr(string.Format(CultureInfo.InvariantCulture, formula, 10)));

        // The coupon date before the settlement is the serial number 141 or 325.
        Assert.IsTrue(XLWorkbook.EvaluateExpr(string.Format(CultureInfo.InvariantCulture, formula, 141).Replace("DATE(1900,5,20)", "DATE(1900,11,20)")).IsNumber);
    }

    [TestCase("VDB(100,250,5,0,1)", -150)] // The first period has the full difference
    [TestCase("VDB(100,250,5,0,0.5)", -75)]
    [TestCase("VDB(100,250,5,1,3)", 0)]
    [TestCase("VDB(100,250,5,0,3,2,TRUE)", 0)] // The declining balance has no negative depreciation
    [TestCase("VDB(1000,100,5,0,2,0)", 360)] // The straight-line depreciation is greater from the first period
    [TestCase("VDB(1000,100,5,0,2,0,TRUE)", 0)]
    [TestCase("MIRR({-10,-20},0.1,0.1)", -1)]
    [TestCase("COMBINA(0,0)", 1)]
    [TestCase("PERMUTATIONA(0,2)", 0)]
    [TestCase("SERIESSUM(-4,0.5,1,{7,8})", 0)] // The roots of a negative number have no effect
    [TestCase("SERIESSUM(-4,0,0.5,{7,8,9})", -29)]
    [TestCase("ATANH(1E-9)", 1e-9)]
    [TestCase("ATANH(-0.0001)", -0.00010000000033333333)]
    [TestCase("ACOTH(1E+90)", 1e-90)]
    [TestCase("ACOTH(-20000)", -5.0000000041666666e-5)]
    [TestCase("ASINH(-1E+10)", -23.718998110500401)]
    [TestCase("ASINH(-1E-9)", -1.0000000822403709e-9)] // Excel uses the logarithm of 1+1E-9
    [TestCase("WEIBULL.DIST(0,1,3,FALSE)", 0)]
    [TestCase("CHISQ.DIST(0,2,FALSE)", 0.5)] // Same distribution as GAMMA.DIST(0,1,2,FALSE)
    [TestCase("MODE(5,\"7\",\"7\",5)", 5)]
    [TestCase("MODE.SNGL(4,TRUE,TRUE,4)", 4)]
    [TestCase("MODE.MULT(4,\"x\",4)", 4)]
    [TestCase("CONVERT(2,\"pc\",\"J\")", 8.368e-12)]
    [TestCase("CONVERT(1,\"J\",\"pc\")", 239005736137.66733)]
    [TestCase("CONVERT(2,\"pc\",\"m\")", 6.1713551625631064e16)]
    [TestCase("CONVERT(2,\"SI_at\",\"Pa\")", 196133.02)]
    [TestCase("CONVERT(2,\"kK\",\"Rank\")", 3.6)]
    [TestCase("CONVERT(9,\"Rank\",\"kK\")", 0.005)]
    [TestCase("CONVERT(0,\"Reau\",\"kK\")", 273.15)]
    [TestCase("CONVERT(1,\"kK\",\"C\")", 726.85)] // The other units use the prefix
    [Issue("335")]
    [Issue("336")]
    public void Function_has_a_number_at_the_limit(string formula, double expected)
    {
        Assert.AreEqual(expected, Evaluate(formula), 1e-14 * System.Math.Abs(expected));
    }

    [TestCase("PV(-0.9,1000,5)", XLError.DivisionByZero)] // The growth is too small for a double
    [TestCase("PV(2,1000,5)", XLError.NumberInvalid)] // The growth is too large for a double
    [TestCase("DB(1000,100,2147483648,1)", XLError.NumberInvalid)]
    [TestCase("PRICEMAT(40000,40100,40000,0.05,0.06)", XLError.NumberInvalid)]
    [TestCase("COMBINA(0,1)", XLError.NumberInvalid)]
    [TestCase("COMBINA(2147483647,1)", XLError.NumberInvalid)]
    [TestCase("ACCRINT(DATE(1900,1,10),DATE(1900,5,20),DATE(1900,3,1),0.05,1000,2)", XLError.NumberInvalid)] // The coupon date is before 1900
    [TestCase("COMBINA(2147483646,2)", XLError.NumberInvalid)]
    [TestCase("PERMUT(2147483647,1)", XLError.NumberInvalid)]
    [TestCase("PERMUTATIONA(2147483647,1)", XLError.NumberInvalid)]
    [TestCase("SERIESSUM(0,-1,1,{1,1})", XLError.NumberInvalid)]
    [TestCase("SERIESSUM(0,1,-1,{1,1})", XLError.NumberInvalid)] // Zero to the power of zero is not defined
    [TestCase("ACOTH(-1)", XLError.NumberInvalid)]
    [TestCase("ASINH(-1E+200)", XLError.NumberInvalid)] // The square is too large for a double
    [TestCase("ASINH(1E+308)", XLError.NumberInvalid)]
    [TestCase("BETA.INV(1,3,3)", XLError.NumberInvalid)]
    [TestCase("GAMMA.DIST(0,1,4,FALSE)", XLError.NumberInvalid)]
    [TestCase("GAMMA.DIST(1E200,2,1E-200,TRUE)", XLError.NumberInvalid)]
    [TestCase("GAMMA.DIST(1E200,2,1E-200,FALSE)", XLError.NumberInvalid)]
    [TestCase("EXPON.DIST(1E200,1E200,TRUE)", XLError.NumberInvalid)]
    [TestCase("EXPON.DIST(1E200,1E200,FALSE)", XLError.NumberInvalid)]
    [TestCase("WEIBULL.DIST(1E200,2,1,TRUE)", XLError.NumberInvalid)]
    [TestCase("WEIBULL.DIST(1E200,2,1,FALSE)", XLError.NumberInvalid)]
    [TestCase("NEGBINOM.DIST(3,2,1,FALSE)", XLError.NumberInvalid)]
    [TestCase("NEGBINOM.DIST(3,2,1,TRUE)", XLError.NumberInvalid)]
    [TestCase("NORMDIST(0,0,EXP(-709),FALSE)", XLError.DivisionByZero)] // The divisor is 0 for Excel
    [TestCase("NORMDIST(0,0,EXP(-714),FALSE)", XLError.NumberInvalid)] // The standard deviation is 0 for Excel
    [TestCase("NEGBINOMDIST(3,2,0)", XLError.NumberInvalid)]
    [TestCase("T.DIST(2,0.9,FALSE)", XLError.DivisionByZero)]
    [TestCase("T.DIST(2,0.9,TRUE)", XLError.NumberInvalid)]
    [TestCase("T.DIST(2,-1,FALSE)", XLError.NumberInvalid)]
    [TestCase("T.DIST(1,10000000001,TRUE)", XLError.NumberInvalid)]
    [TestCase("T.INV.2T(0.5,10000000001)", XLError.NumberInvalid)]
    [TestCase("TINV(0.5,10000000001)", XLError.NumberInvalid)]
    [TestCase("T.INV(0.5,10000000001)", XLError.NumberInvalid)] // No result of Excel is recorded. The limit is that of T.INV.2T.
    [TestCase("T.DIST.RT(1,10000000001)", XLError.NumberInvalid)] // No result of Excel is recorded. The limit is that of T.DIST.
    [TestCase("TDIST(1,10000000001,1)", XLError.NumberInvalid)] // No result of Excel is recorded. The limit is that of T.DIST.
    [TestCase("MODE(TRUE,TRUE,4)", XLError.NoValueAvailable)]
    [TestCase("MODE(4,,4)", XLError.IncompatibleValue)]
    [TestCase("TRIMMEAN({1,2,3},TRUE)", XLError.NumberInvalid)]
    [TestCase("DEC2BIN(\"x\",0)", XLError.NumberInvalid)] // The number of digits has a priority over the text
    [TestCase("DEC2HEX(\"x\",11)", XLError.NumberInvalid)]
    [TestCase("DEC2OCT(\"x\",4)", XLError.IncompatibleValue)]
    [TestCase("DEC2OCT(#N/A,0)", XLError.NumberInvalid)]
    [TestCase("CONVERT(1,\"pc\",\"Pa\")", XLError.NoValueAvailable)]
    [Issue("335")]
    [Issue("336")]
    public void Function_has_an_error_at_the_limit(string formula, XLError expected)
    {
        Assert.AreEqual(expected, XLWorkbook.EvaluateExpr(formula));
    }

    [TestCase("COVAR(A1,5)", XLError.IncompatibleValue)]
    [TestCase("COVARIANCE.P(5,A1)", XLError.IncompatibleValue)]
    [TestCase("COVARIANCE.S(A1,5)", XLError.IncompatibleValue)]
    [TestCase("COVAR(B1,5)", XLError.DivisionByZero)]
    [TestCase("COVARIANCE.S(B1,5)", XLError.DivisionByZero)]
    [TestCase("GCD(A1,A2)", XLError.IncompatibleValue)]
    [TestCase("LCM(A1,A2)", XLError.IncompatibleValue)]
    [TestCase("PERCENTRANK(A1,5)", XLError.NoValueAvailable)]
    [TestCase("PERCENTRANK.EXC(A1,5)", XLError.NoValueAvailable)]
    [TestCase("PERCENTRANK(B1,5)", XLError.NumberInvalid)]
    [TestCase("LINEST({1;2;4},A1)", XLError.CellReference)]
    [TestCase("TREND({1;2;4},A1)", XLError.CellReference)]
    [TestCase("LINEST({1;2;4},B1)", XLError.CellReference)]
    [TestCase("MODE(4,B1,4)", XLError.IncompatibleValue)]
    [TestCase("RANK(4,C1:C2,\"1\")", XLError.IncompatibleValue)]
    [TestCase("RANK.EQ(4,C1:C2,\"1\")", XLError.IncompatibleValue)]
    [Issue("336")]
    public void Function_has_an_error_for_a_cell_without_a_number(string formula, XLError expected)
    {
        using var wb = CreateWorkbook();
        Assert.AreEqual(expected, wb.Worksheet(1).Evaluate(formula));
    }

    [TestCase("GCD(A1,C1:C2)", 2)]
    [TestCase("LCM(C1,A1,C2)", 12)]
    [TestCase("LCM(A1:A2)", 0)]
    [TestCase("LCM(C1:C3)", 0)] // A blank cell in an area is the number 0
    [TestCase("RANK(4,C1:C2,A1)", 2)]
    [Issue("336")]
    public void Function_uses_blank_cells(string formula, double expected)
    {
        using var wb = CreateWorkbook();
        Assert.AreEqual(expected, wb.Worksheet(1).Evaluate(formula));
    }

    [TestCase("AND(\" TRUE \",TRUE)", true)]
    [TestCase("OR(\"  false\",FALSE)", false)]
    [TestCase("OR(FALSE,\" TRUE\")", false)]
    [TestCase("_xlfn.XOR(\"true  \",FALSE)", false)]
    [Issue("336")]
    [Issue("391")]
    public void Logical_function_skips_a_logical_text_with_spaces(string formula, bool expected)
    {
        Assert.AreEqual(expected, XLWorkbook.EvaluateExpr(formula));
    }

    [TestCase("AND(\" x \")")]
    [TestCase("OR(\" \")")]
    [TestCase("IF(\" TRUE \",1,2)")]
    [Issue("336")]
    public void Text_that_is_not_a_logical_value_is_an_error(string formula)
    {
        Assert.AreEqual(XLError.IncompatibleValue, XLWorkbook.EvaluateExpr(formula));
    }

    private static XLWorkbook CreateWorkbook()
    {
        var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("B1").Value = "text";
        ws.Cell("C1").Value = 4;
        ws.Cell("C2").Value = 6;
        return wb;
    }

    private static double Evaluate(string formula) => (double)XLWorkbook.EvaluateExpr(formula);
}
