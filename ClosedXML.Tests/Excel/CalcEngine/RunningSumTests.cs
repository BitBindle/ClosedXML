using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

/// <summary>
/// Tests for the order of the additions and for a last sum that is almost zero. The results of Excel 365 are the source of
/// the expected values.
/// </summary>
[TestFixture]
[Issue("20")]
[SetCulture("en-US")]
public class RunningSumTests
{
    // The last addition gives zero, if its result is almost zero.
    [TestCase("SUM(1.3,1E16,-1E16)", 0)]
    [TestCase("SUM({1.3,1E16,-1E16})", 0)]
    [TestCase("SUM(1E15,0.3,-1E15)", 0)]
    [TestCase("SUM(0.5,-0.4,-0.1)", 0)]
    [TestCase("SUM(-0.1,0.5,-0.4)", 0)]
    [TestCase("SUM(2^53,7*2,-(2^53))", 0)]
    [TestCase("SUM(1,2^-50,-1)", 0)]
    [TestCase("SUM(2^-50,1,-1)", 0)]
    [TestCase("SUM(1,2^-49,-1)", 1.7763568394002505E-15)]
    [TestCase("SUM(1,-(1-2^-50))", 0)]
    [TestCase("SUM(1,-(1-2^-49))", 1.7763568394002505E-15)]
    [TestCase("SUM(0.5,-0.4)", 0.09999999999999998)]
    [TestCase("1*SUM(0.5,-0.4,-0.1)", 0)]
    [TestCase("AVERAGE(0.5,-0.4,-0.1)*3", 0)]
    // An addition before the last one gives the exact result.
    [TestCase("SUM(1.3,1E16,-1E16,0)", 2)]
    [TestCase("SUM(1.3,1E16,-1E16,FALSE)", 2)]
    [TestCase("SUM(1.3,1E16,-1E16,TRUE)", 3)]
    [TestCase("SUM(1E16,2,-1E16,0.5)", 2.5)]
    [TestCase("SUM(2,1E16,-1E16,1E-15)", 2.000000000000001)]
    [TestCase("SUM({0.25,1E16,1,0.1,-1E16,-0.4,-0.3,-0.1})", -0.7999999999999999)]
    // A function that calls SUM or AVERAGE for each group has the same rule.
    [TestCase("BYROW({1.3,1E16,-1E16},SUM)", 0)]
    [TestCase("REDUCE(5,{1},LAMBDA(a,b,AVERAGE(1.3,1E16,-1E16)))", 0)]
    [TestCase("INDEX(GROUPBY({1;1;1},{1.3;1E16;-1E16},SUM,0,0),1,2)", 0)]
    [TestCase("INDEX(PIVOTBY({1;1;1},{1;1;1},{1.3;1E16;-1E16},SUM,0,0,,0),2,2)", 0)]
    // Microsoft describes PERCENTOF as SUM(data_subset)/SUM(data_all).
    [TestCase("PERCENTOF({1.3,1E16,-1E16},1)", 0)]
    [TestCase("PERCENTOF({1.3,1E16,-1E16,0},1)", 2)]
    [TestCase("INDEX(GROUPBY({1;1;1;2},{1.3;1E16;-1E16;1},PERCENTOF,0,0),1,2)", 0)]
    // The functions with a criterion and SUMPRODUCT do not correct the last addition.
    [TestCase("SUMPRODUCT({0.5,-0.4,-0.1})", -2.7755575615628914E-17)]
    public void Sum_corrects_only_last_addition(string formula, double expected)
    {
        using var wb = new XLWorkbook();
        Assert.AreEqual(expected, wb.AddWorksheet().Evaluate(formula));
    }

    [TestCase("SUM(A1:A3)", 0)]
    [TestCase("SUM(A1:A5)", 0)]
    [TestCase("SUM(A1:A6)", 2)]
    [TestCase("SUM(A1:A3,B1:B3)", 0)]
    [TestCase("AVERAGE(A1:A3)", 0)]
    [TestCase("AVERAGEA(A1:A3)", 0)]
    [TestCase("SUBTOTAL(1,A1:A3)", 0)]
    [TestCase("SUBTOTAL(101,A1:A3)", 0)]
    [TestCase("SUBTOTAL(9,A1:A3)", 0)]
    [TestCase("SUBTOTAL(109,A1:A3)", 0)]
    [TestCase("AGGREGATE(1,6,A1:A3)", 0)]
    [TestCase("AGGREGATE(9,6,A1:A3)", 0)]
    [TestCase("SUMIF(A1:A3,\"<>x\")", 2)]
    [TestCase("SUMPRODUCT(A1:A3)", 2)]
    [TestCase("SUMIFS(A1:A3,A1:A3,\"<>x\")", 2)]
    [TestCase("AVERAGEIF(A1:A3,\"<>x\")*3", 2)]
    [TestCase("AVERAGEIFS(A1:A3,A1:A3,\"<>x\")*3", 2)]
    public void Cell_that_is_not_number_is_not_last_addition(string formula, double expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = 1.3;
        ws.Cell("A2").Value = 1E+16;
        ws.Cell("A3").Value = -1E+16;
        ws.Cell("A5").Value = "x";
        ws.Cell("A6").Value = 0;
        Assert.AreEqual(expected, ws.Evaluate(formula));
    }

    [Test]
    public void Database_functions_give_exact_sum()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new object[] { "v", 0.1, 0.2, -0.3 });
        ws.Cell("C1").Value = "v";
        Assert.AreEqual(0, ws.Evaluate("SUM(A2:A4)"));
        Assert.AreEqual(5.551115123125783E-17, ws.Evaluate("DSUM(A1:A4,\"v\",C1:C2)"));
        Assert.AreEqual(1.850371707708594E-17, ws.Evaluate("DAVERAGE(A1:A4,\"v\",C1:C2)"));
    }

    [Test]
    public void Range_adds_cells_row_by_row()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = 0.5;
        ws.Cell("B1").Value = -0.1;
        ws.Cell("A2").Value = -0.3;
        ws.Cell("B2").Value = -0.4;
        Assert.AreEqual(-0.3, ws.Evaluate("SUM(A1:B2)"));
        Assert.AreEqual(-0.30000000000000004, ws.Evaluate("SUM(A1:A2,B1:B2)"));
    }
}
