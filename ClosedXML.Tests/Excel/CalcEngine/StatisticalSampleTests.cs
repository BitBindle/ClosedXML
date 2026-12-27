using System;
using System.Linq;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

/// <summary>
/// Tests of the statistical functions that take a list of numbers.
/// </summary>
[TestFixture]
[Issue("20")]
public class StatisticalSampleTests
{
    [TestCase("COVARIANCE.S({2,4,8},{5,11,12})", 9.666666667, 1e-9)]
    [TestCase("COVARIANCE.P({3,2,4,5,6},{9,7,12,15,17})", 5.2, 1e-9)]
    [TestCase("CHISQ.TEST({58,35;11,25;10,23},{45.35,47.65;17.56,18.44;16.09,16.91})", 0.0003082, 1e-7)]
    [TestCase("CHITEST({58,35;11,25;10,23},{45.35,47.65;17.56,18.44;16.09,16.91})", 0.0003081920170083089, 1e-15)]
    [TestCase("FISHERINV(0.972955)", 0.75, 1e-6)]
    [TestCase("FORECAST.LINEAR(30,{6,7,9,15,21},{20,28,31,38,40})", 10.607253, 1e-6)]
    [TestCase("F.TEST({6;7;9;15;21},{20;28;31;38;40})", 0.64831785, 1e-8)]
    [TestCase("FTEST({6;7;9;15;21},{20;28;31;38;40})", 0.6483178467861745, 1e-14)]
    [TestCase("HARMEAN(4,5,8,7,11,4,3)", 5.028376, 1e-6)]
    [TestCase("KURT(3,4,5,2,3,4,5,6,4,7)", -0.1517996372084142, 1e-14)]
    [TestCase("MODE.SNGL({5.6,4,4,3,2,4})", 4, 0)]
    [TestCase("PERCENTILE.INC({1,3,2,4},0.3)", 1.9, 1e-12)]
    [TestCase("PERCENTRANK({13,12,11,8,4,3,2,1,1,1},2)", 0.333, 1e-15)]
    [TestCase("PERCENTRANK({13,12,11,8,4,3,2,1,1,1},4)", 0.555, 1e-15)]
    [TestCase("PERCENTRANK.INC({13,12,11,8,4,3,2,1,1,1},8)", 0.666, 1e-15)]
    [TestCase("PERCENTRANK.INC({13,12,11,8,4,3,2,1,1,1},5)", 0.583, 1e-15)]
    [TestCase("PERCENTRANK.EXC({1,2,3,6,6,6,7,8,9},7)", 0.7, 1e-15)]
    [TestCase("PERCENTRANK.EXC({1,2,3,6,6,6,7,8,9},5.43)", 0.381, 1e-15)]
    [TestCase("PERCENTRANK.EXC({1,2,3,6,6,6,7,8,9},5.43,1)", 0.3, 1e-15)]
    [TestCase("PERMUT(100,3)", 970200, 0)]
    [TestCase("PERMUT(3,2)", 6, 0)]
    [TestCase("PERMUTATIONA(3,2)", 9, 0)]
    [TestCase("PERMUTATIONA(2,2)", 4, 0)]
    [TestCase("PROB({0;1;2;3},{0.2;0.3;0.1;0.4},2)", 0.1, 1e-15)]
    [TestCase("PROB({0;1;2;3},{0.2;0.3;0.1;0.4},1,3)", 0.8, 1e-15)]
    [TestCase("QUARTILE.EXC({6,7,15,36,39,40,41,42,43,47,49},1)", 15, 0)]
    [TestCase("QUARTILE.EXC({6,7,15,36,39,40,41,42,43,47,49},3)", 43, 0)]
    [TestCase("QUARTILE.INC({1,2,4,7,8,9,10,12},1)", 3.5, 0)]
    [TestCase("SKEW(3,4,5,2,3,4,5,6,4,7)", 0.3595430714067971, 1e-14)]
    [TestCase("SKEW.P(3,4,5,2,3,4,5,6,4,7)", 0.3031933393541437, 1e-14)]
    [TestCase("STANDARDIZE(42,40,1.5)", 1.33333333, 1e-8)]
    [TestCase("STEYX({2,3,9,1,8,7,5},{6,5,11,7,5,4,4})", 3.305719, 1e-6)]
    [TestCase("TRIMMEAN({4,5,6,7,2,3,4,5,1,2,3},0.2)", 3.778, 1e-3)]
    [TestCase("T.TEST({3,4,5,8,9,1,2,4,5},{6,19,3,2,14,4,5,17,1},2,1)", 0.1960157849252821, 1e-14)]
    [TestCase("TTEST({3,4,5,8,9,1,2,4,5},{6,19,3,2,14,4,5,17,1},2,2)", 0.1919958867603962, 1e-14)]
    [TestCase("T.TEST({3,4,5,8,9,1,2,4,5},{6,19,3,2,14,4,5,17,1},2,3)", 0.2022939233686779, 1e-14)]
    [TestCase("T.TEST({3,4,5,8,9,1,2,4,5},{6,19,3,2,14,4,5,17,1},1.9,2.9)", 0.0959979433801981, 1e-14)] // Truncated to 1 and 2
    [TestCase("Z.TEST({3,6,7,8,6,5,4,2,1,9},4)", 0.09057419685136376, 1e-14)]
    [TestCase("ZTEST({3,6,7,8,6,5,4,2,1,9},4)", 0.090574, 1e-6)]
    [TestCase("ZTEST({3,6,7,8,6,5,4,2,1,9},6)", 0.863043, 1e-6)]
    [TestCase("Z.TEST({3,6,7,8,6,5,4,2,1,9},4,2)", 0.04099516050019149, 1e-14)]
    public void Function_of_sample(string formula, double expected, double tolerance)
    {
        Assert.AreEqual(expected, (double)XLWorkbook.EvaluateExpr(formula), tolerance);
    }

    [TestCase("CHISQ.TEST({58,35,11,25,10,23},{45.35,47.65,17.56,18.44,16.09,16.91})", 0.006376242215026083)] // 5 degrees of freedom for a row
    [TestCase("CHISQ.TEST({58;35;11;25;10;23},{45.35;47.65;17.56;18.44;16.09;16.91})", 0.006376242215026083)]
    [TestCase("CHISQ.TEST({1,2,\"a\"},{1,2,5})", 1)]
    [TestCase("KURT({1,2,3,9,TRUE,\"5\"})", 3.014360041623309)] // A text and a logical value in an array are skipped
    [TestCase("KURT(1,2,\"3\",9)", 3.014360041623309)]
    [TestCase("SKEW(1E9+4,1E9+7,1E9+13,1E9+16,1E9+100)", 2.15985854482315)]
    [TestCase("PERCENTILE.EXC({1,2,3,4,5,6,7,8,9},0.1)", 1)]
    [TestCase("PERCENTILE.EXC({1,2,3,4,5,6,7,8,9},0.9)", 9)]
    [TestCase("PERCENTILE.EXC({3,1,2},0.4)", 1.6)]
    [TestCase("PERCENTILE.EXC(7,0.5)", 7)]
    [TestCase("QUARTILE.EXC({1,2,3},1.9)", 1)]
    [TestCase("PERCENTRANK({5},5)", 1)]
    [TestCase("PERCENTRANK.EXC({5},5)", 0.5)]
    [TestCase("PERCENTRANK({1,2,3,4},1)", 0)]
    [TestCase("PERCENTRANK({1,2,3,4},4)", 1)]
    [TestCase("PERCENTRANK({1,2,2,3},2)", 0.333)]
    [TestCase("PERCENTRANK({1,2,2,3},2.5)", 0.833)] // The last of the equal numbers is the previous number
    [TestCase("PERCENTRANK({1,2,3,4},2,2.9)", 0.33)]
    [TestCase("PERCENTRANK({1,2,3,4},2,20)", 0.333333333333333)]
    [TestCase("PERCENTRANK.EXC({1,2,3,4,5,6,7,8,9},3)", 0.3)]
    [TestCase("PERMUT(5.9,2.9)", 20)]
    [TestCase("PERMUT(5,0)", 1)]
    [TestCase("PERMUTATIONA(3.9,2.9)", 9)]
    [TestCase("PERMUTATIONA(0,0)", 1)]
    [TestCase("PROB({1,2,3},{0.1,0.2,0.7},5)", 0)]
    [TestCase("PROB({1,2,3},{0.1,0.2,0.7},1,)", 0)] // An omitted upper limit is 0
    [TestCase("PROB({1,2,\"x\",3},{0.1,0.2,0.5,0.7},1,2)", 0.3)]
    [TestCase("STEYX({3,5,7,9},{1,2,3,4})", 0)]
    [TestCase("TRIMMEAN({1,2,3,4,5,6,7,8,9,100},0.1)", 14.5)] // One point can't be removed from both ends
    [TestCase("TRIMMEAN({1,2,3,4,5,6,7,8,9,100},0.2)", 5.5)]
    [TestCase("TRIMMEAN({5,1,30},0.99)", 5)]
    [TestCase("TRIMMEAN({5,1,30},0)", 12)]
    [TestCase("HARMEAN({2,TRUE,\"5\"},6)", 3)]
    [TestCase("FISHERINV(0)", 0)]
    // No result of Excel is recorded for equal numbers. Its steps have no rule for them. The mean differs from 0.1 in the last digit, so the variance is not 0.
    [TestCase("KURT(0.1,0.1,0.1,0.1,0.1,0.1)", -3.3333333333333335)]
    [TestCase("SKEW(0.1,0.1,0.1)", -2.449489742783179)]
    [TestCase("SKEW.P(0.1,0.1,0.1)", -1)]
    [TestCase("SLOPE({1,2,3},{0.1,0.1,0.1})", 0)]
    // The difference of the numbers is out of the range of a double.
    [TestCase("PERCENTRANK({-1E308,1E308},-5E307)", 0.25)]
    [TestCase("FISHERINV(1000)", 1)]
    [TestCase("Z.TEST({1,2,3},100)", 1)]
    [TestCase("T.TEST({1,2},{1,2,3},2,2)", 0.590801208053989)]
    [TestCase("T.TEST({1,2},{1,1},2,3)", 0.5)] // One sample without a variance
    public void Function_of_special_sample(string formula, double expected)
    {
        Assert.AreEqual(expected, (double)XLWorkbook.EvaluateExpr(formula), 1e-13);
    }

    [TestCase("CHISQ.TEST({1,2},{1,2,3})", XLError.NoValueAvailable)]
    [TestCase("CHISQ.TEST(1,1)", XLError.NoValueAvailable)]
    [TestCase("CHISQ.TEST({1,2},{0,3})", XLError.DivisionByZero)]
    [TestCase("CHISQ.TEST({1,2},{-1,3})", XLError.NumberInvalid)]
    [TestCase("CHISQ.TEST({\"a\",\"b\"},{1,3})", XLError.DivisionByZero)]
    [TestCase("CHISQ.TEST({1,#N/A},{1,3})", XLError.NoValueAvailable)]
    [TestCase("COVARIANCE.S({1},{2})", XLError.DivisionByZero)]
    [TestCase("COVARIANCE.S({1,2},{2})", XLError.NoValueAvailable)]
    [TestCase("COVARIANCE.P({1,2},{2})", XLError.NoValueAvailable)]
    [TestCase("F.TEST({1},{2,3})", XLError.DivisionByZero)]
    [TestCase("F.TEST({1,2},{3,3})", XLError.DivisionByZero)]
    [TestCase("F.TEST({1,#N/A},{3,3})", XLError.NoValueAvailable)]
    [TestCase("F.TEST({1,2},{#NUM!,3})", XLError.NumberInvalid)]
    [TestCase("FREQUENCY({1,#N/A},{3})", XLError.NoValueAvailable)]
    [TestCase("FREQUENCY({1,#NUM!},{#N/A,3})", XLError.NumberInvalid)]
    [TestCase("FREQUENCY({1,2},\"x\")", XLError.IncompatibleValue)]
    [TestCase("HARMEAN(1,0)", XLError.NumberInvalid)]
    [TestCase("HARMEAN(1,-2)", XLError.NumberInvalid)]
    [TestCase("HARMEAN({TRUE})", XLError.NoValueAvailable)]
    [TestCase("HARMEAN(1,\"x\")", XLError.IncompatibleValue)]
    [TestCase("KURT(1,2,4)", XLError.DivisionByZero)]
    [TestCase("KURT(1,2,3,#N/A)", XLError.NoValueAvailable)]
    [TestCase("SKEW(1,2)", XLError.DivisionByZero)]
    [TestCase("SKEW(1,2,#N/A)", XLError.NoValueAvailable)]
    [TestCase("SKEW.P(1,2)", XLError.DivisionByZero)]
    [TestCase("SKEW.P(1,2,#N/A)", XLError.NoValueAvailable)]
    [TestCase("MODE.MULT({1,2,3})", XLError.NoValueAvailable)]
    [TestCase("MODE.MULT({1,#DIV/0!,1})", XLError.DivisionByZero)]
    [TestCase("PERCENTILE.EXC({1,2,3},0)", XLError.NumberInvalid)]
    [TestCase("PERCENTILE.EXC({1,2,3},1)", XLError.NumberInvalid)]
    [TestCase("PERCENTILE.EXC({1,2,3},0.24)", XLError.NumberInvalid)]
    [TestCase("PERCENTILE.EXC({1,2,3},0.76)", XLError.NumberInvalid)]
    [TestCase("PERCENTILE.EXC({TRUE},0.5)", XLError.NumberInvalid)]
    [TestCase("PERCENTILE.EXC({#N/A},0.5)", XLError.NoValueAvailable)]
    [TestCase("PERCENTILE.EXC({1,2,3},\"x\")", XLError.IncompatibleValue)]
    [TestCase("QUARTILE.EXC({1,2,3},0.9)", XLError.NumberInvalid)]
    [TestCase("QUARTILE.EXC({1,2,3},4)", XLError.NumberInvalid)]
    [TestCase("QUARTILE.INC({1,2,3},5)", XLError.NumberInvalid)]
    [TestCase("PERCENTRANK({1,2,3},0.9)", XLError.NoValueAvailable)]
    [TestCase("PERCENTRANK({1,2,3},3.1)", XLError.NoValueAvailable)]
    [TestCase("PERCENTRANK({TRUE},1)", XLError.NumberInvalid)]
    [TestCase("PERCENTRANK({1,2,3},2,0.9)", XLError.NumberInvalid)]
    [TestCase("PERCENTRANK({1,2,3},\"x\")", XLError.IncompatibleValue)]
    [TestCase("PERCENTRANK({1,2,3},2,\"x\")", XLError.IncompatibleValue)]
    [TestCase("PERCENTRANK.EXC({1,#N/A,3},2)", XLError.NoValueAvailable)]
    [TestCase("PERMUT(3,-1)", XLError.NumberInvalid)]
    [TestCase("PERMUT(3,4)", XLError.NumberInvalid)]
    [TestCase("PERMUT(1E300,1E299)", XLError.NumberInvalid)]
    [TestCase("PERMUTATIONA(-1,1)", XLError.NumberInvalid)]
    [TestCase("PERMUTATIONA(1,-1)", XLError.NumberInvalid)]
    [TestCase("PERMUTATIONA(1000,1000)", XLError.NumberInvalid)]
    [TestCase("PROB({1,2},{0,1},1)", XLError.NumberInvalid)]
    [TestCase("PROB({1,2},{-0.1,1.1},1)", XLError.NumberInvalid)]
    [TestCase("PROB({1,2},{0.5,0.4},1)", XLError.NumberInvalid)]
    [TestCase("PROB({1,2,3},{0.5,0.5},1)", XLError.NoValueAvailable)]
    [TestCase("PROB({1,2},{0.5,0.5},\"x\")", XLError.IncompatibleValue)]
    [TestCase("PROB({1,2},{0.5,0.5},1,\"x\")", XLError.IncompatibleValue)]
    [TestCase("STANDARDIZE(1,1,0)", XLError.NumberInvalid)]
    [TestCase("STEYX({1,2},{1,2})", XLError.DivisionByZero)]
    [TestCase("STEYX({1,2,3},{1,1,1})", XLError.DivisionByZero)]
    [TestCase("STEYX({1,2,3},{1,2})", XLError.NoValueAvailable)]
    [TestCase("TRIMMEAN({1,2,3},-0.1)", XLError.NumberInvalid)]
    [TestCase("TRIMMEAN({1,2,3},1.1)", XLError.NumberInvalid)]
    [TestCase("TRIMMEAN({1,2},1)", XLError.NumberInvalid)]
    [TestCase("TRIMMEAN({TRUE},0)", XLError.NumberInvalid)]
    [TestCase("TRIMMEAN({#N/A},0)", XLError.NoValueAvailable)]
    [TestCase("T.TEST({1,2},{1,2,3},2,1)", XLError.NoValueAvailable)]
    [TestCase("T.TEST({1,2},{1,3},0,1)", XLError.NumberInvalid)]
    [TestCase("T.TEST({1,2},{1,3},3,1)", XLError.NumberInvalid)]
    [TestCase("T.TEST({1,2},{1,3},1,0)", XLError.NumberInvalid)]
    [TestCase("T.TEST({1,2},{1,3},1,4)", XLError.NumberInvalid)]
    [TestCase("T.TEST({1,2},{1,3},\"x\",1)", XLError.IncompatibleValue)]
    [TestCase("T.TEST({1,2},{1,3},1,\"x\")", XLError.IncompatibleValue)]
    [TestCase("T.TEST({1},{1},1,1)", XLError.DivisionByZero)]
    [TestCase("T.TEST({1,2},{2,3},1,1)", XLError.DivisionByZero)]
    [TestCase("T.TEST({1,2},{2},1,2)", XLError.DivisionByZero)]
    [TestCase("T.TEST({1,1},{2,2},1,3)", XLError.DivisionByZero)]
    [TestCase("T.TEST({1,#N/A},{2,2},1,3)", XLError.NoValueAvailable)]
    [TestCase("T.TEST({1,2},{2,#N/A},1,3)", XLError.NoValueAvailable)]
    [TestCase("Z.TEST({TRUE},1)", XLError.NoValueAvailable)]
    [TestCase("Z.TEST({1},1)", XLError.DivisionByZero)]
    [TestCase("Z.TEST({1,1},1)", XLError.DivisionByZero)]
    [TestCase("Z.TEST({1,2},1,0)", XLError.NumberInvalid)]
    [TestCase("Z.TEST({1,2},\"x\")", XLError.IncompatibleValue)]
    [TestCase("Z.TEST({1,2},1,\"x\")", XLError.IncompatibleValue)]
    [TestCase("Z.TEST({1,#N/A},1)", XLError.NoValueAvailable)]
    // Excel uses 0 for a square that is too large.
    [TestCase("KURT({0,0,1E200,1E200,0.5})", XLError.DivisionByZero)]
    [TestCase("SKEW({0,0,1E200,0.5})", XLError.DivisionByZero)]
    [TestCase("SKEW.P({0,0,1E200,0.5})", XLError.DivisionByZero)]
    [TestCase("SKEW({1.3E154,-1.3E154,5E153,-5E153})", XLError.NumberInvalid)]
    [TestCase("T.TEST({0,1.35E154},{0,-1.35E154},2,2)", XLError.DivisionByZero)] // The sum of the squares is 0 for Excel
    [TestCase("T.TEST({0,1.35E154},{0,-1.35E154},2,3)", XLError.DivisionByZero)]
    [TestCase("STEYX({1,2,4},{1E200,2E200,4E200})", XLError.NumberInvalid)]
    [TestCase("T.TEST({1E200,2,3},{1,5,3},2,1)", XLError.NumberInvalid)]
    [TestCase("T.TEST({1E200,2,3},{1,5,3},2,2)", XLError.NumberInvalid)]
    [TestCase("F.TEST({1E200,2,3},{1,5,3})", XLError.NumberInvalid)]
    [TestCase("Z.TEST({1E200,2,3},3)", XLError.NumberInvalid)]
    [TestCase("SLOPE({1,2,4},{1E200,2E200,4E200})", XLError.NumberInvalid)]
    [TestCase("CORREL({1,2,4},{1E200,2E200,4E200})", XLError.NumberInvalid)]
    [TestCase("RSQ({1,2,4},{1E200,2E200,4E200})", XLError.NumberInvalid)]
    [TestCase("FORECAST.LINEAR(3E200,{1,2,4},{1E200,2E200,4E200})", XLError.NumberInvalid)]
    // The ratio of the variances, or a reciprocal, is out of the range of a double.
    [TestCase("F.TEST({0,1E150},{0,1E-150})", XLError.NumberInvalid)]
    [TestCase("F.TEST({0,1E-150},{0,1E150})", XLError.NumberInvalid)]
    [TestCase("HARMEAN(EXP(-737),5)", XLError.NumberInvalid)]
    public void Function_of_sample_error(string formula, XLError expected)
    {
        Assert.AreEqual(expected, XLWorkbook.EvaluateExpr(formula));
    }

    [Test]
    public void References_skip_values_that_are_not_numbers()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new XLCellValue[] { 1, "text", 2, true, 4, Blank.Value, 9 });
        ws.Cell("B1").InsertData(new XLCellValue[] { 3, 5, 8, 7, 1, 4, 2 });

        AssertSame("HARMEAN(A1:A7)", "HARMEAN(1,2,4,9)");
        AssertSame("KURT(A1:A7)", "KURT(1,2,4,9)");
        AssertSame("SKEW(A1:A7)", "SKEW(1,2,4,9)");
        AssertSame("SKEW.P(A1:A7)", "SKEW.P(1,2,4,9)");
        AssertSame("PERCENTILE.EXC(A:A,0.3)", "PERCENTILE.EXC({1,2,4,9},0.3)");
        AssertSame("PERCENTRANK(A1:A7,3)", "PERCENTRANK({1,2,4,9},3)");
        AssertSame("TRIMMEAN(A1:A7,0.5)", "3");
        AssertSame("Z.TEST(A1:A7,3)", "Z.TEST({1,2,4,9},3)");
        AssertSame("F.TEST(A1:A7,B1:B7)", "F.TEST({1,2,4,9},{3,5,8,7,1,4,2})");
        AssertSame("T.TEST(A1:A7,B1:B7,2,3)", "T.TEST({1,2,4,9},{3,5,8,7,1,4,2},2,3)");

        // A pair needs two numbers.
        AssertSame("T.TEST(A1:A7,B1:B7,2,1)", "T.TEST({1,2,4,9},{3,8,1,2},2,1)");
        AssertSame("STEYX(A1:A7,B1:B7)", "STEYX({1,2,4,9},{3,8,1,2})");
        AssertSame("COVARIANCE.S(A1:A7,B1:B7)", "COVARIANCE.S({1,2,4,9},{3,8,1,2})");

        void AssertSame(string formula, string expected)
        {
            var value = ws.Evaluate(formula);
            Assert.IsTrue(value.IsNumber, formula);
            Assert.AreEqual((double)ws.Evaluate(expected), (double)value, 1e-14, formula);
        }
    }

    [TestCase("RANK.AVG(A1,A1:A7)", 5.5)]
    [TestCase("RANK.AVG(3.5,A1:A7,1)", 4)] // The three equal numbers have the positions 3, 4 and 5
    [TestCase("RANK.AVG(3.5,A1:A7)", 3)]
    [TestCase("RANK.AVG(9,A1:A7)", 1)]
    [TestCase("RANK.AVG(1,A1:A7,1)", 1.5)]
    [TestCase("RANK.EQ(3.5,A1:A7,1)", 3)]
    [TestCase("RANK.EQ(3.5,A1:A7)", 2)]
    public void Rank_of_equal_numbers(string formula, double expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new XLCellValue[] { 1, 3.5, 3.5, "text", 9, 3.5, 1 });

        Assert.AreEqual(expected, (double)ws.Evaluate(formula));
        Assert.AreEqual(XLError.NoValueAvailable, ws.Evaluate("RANK.AVG(5,A1:A7)"));
        Assert.AreEqual(XLError.IncompatibleValue, ws.Evaluate("RANK.AVG(1,{1,2})"));
    }

    // The scores and the bins of the documentation.
    [TestCase("FREQUENCY({79;85;78;85;50;81;95;88;97},{70;79;89})", "1;2;4;2")]
    [TestCase("FREQUENCY({79;85;78;85;50;81;95;88;97},{89;70;79})", "4;1;2;2")] // The result has the order of the bins
    [TestCase("FREQUENCY({1;2;3;4},{2;2;3})", "2;0;1;1")] // Only the first of the equal bins has the numbers
    [TestCase("FREQUENCY({1,TRUE;\"3\",4},{2,\"x\";TRUE,3})", "1;0;1")]
    [TestCase("FREQUENCY({TRUE},{2;3})", "0;0;0")]
    [TestCase("FREQUENCY({1;2;3},{TRUE})", "0;3")]
    [TestCase("FREQUENCY({1;2;3},Z1:Z3)", "0;3")] // Blank cells are not bins
    [TestCase("FREQUENCY(5,3)", "0;1")]
    [TestCase("MODE.MULT({1;2;3;4;3;2;1;2;3;5;6;1})", "1;2;3")]
    [TestCase("MODE.MULT({3;1;1;3;7},7)", "3;1;7")]
    [TestCase("MODE.MULT(5,{5,4,4,4,5})", "5;4")]
    public void Result_is_vertical_array(string formula, string expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").SetDynamicFormulaA1(formula);
        _ = ws.Cell("A1").Value;
        Assert.AreEqual(expected, string.Join(";", ws.Column(1).CellsUsed().Select(cell => cell.Value)));

        // A normal formula has the first item.
        Assert.AreEqual(double.Parse(expected.Split(';')[0]), ws.Evaluate(formula));
    }

    [Test]
    public void Array_formula_of_frequency_and_modes_is_calculated_after_change()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new[] { 1, 2, 2, 3, 3 });
        ws.Range("B1:B3").FormulaArrayA1 = "FREQUENCY(A1:A5,{1;2})";
        ws.Range("C1:C3").FormulaArrayA1 = "MODE.MULT(A1:A5)";
        ws.Cell("D1").FormulaA1 = "SUM(FREQUENCY(IF(A1:A5>1,A1:A5),2))";

        Assert.AreEqual("1;2;2", GetValues("B1:B3"));
        Assert.AreEqual(XLError.NoValueAvailable, ws.Cell("C3").Value);
        Assert.AreEqual("2;3", GetValues("C1:C2"));
        Assert.AreEqual(4, ws.Cell("D1").Value);

        ws.Cell("A5").Value = 1;
        Assert.AreEqual("2;2;1", GetValues("B1:B3"));
        Assert.AreEqual("1;2", GetValues("C1:C2"));
        Assert.AreEqual(3, ws.Cell("D1").Value);

        string GetValues(string range) => string.Join(";", ws.Range(range).Cells().Select(cell => cell.Value));
    }

    [Test]
    public void Normal_formula_evaluates_operators_of_paired_arguments_as_arrays()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new[] { 1, 2, 4 });
        ws.Cell("B1").InsertData(new[] { 3, 5, 6 });
        ws.Cell("D9").FormulaA1 = "STEYX(A1:A3*2,B1:B3)";
        ws.Cell("D10").FormulaA1 = "T.TEST(A1:A3*2,B1:B3,2,1)";

        Assert.AreEqual((double)ws.Evaluate("STEYX({2,4,8},{3,5,6})"), (double)ws.Cell("D9").Value, 1e-15);
        Assert.AreEqual((double)ws.Evaluate("T.TEST({2,4,8},{3,5,6},2,1)"), (double)ws.Cell("D10").Value, 1e-15);
    }
}
