using System.Globalization;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

/// <summary>
/// Array constants in normal formulas. Results with a comment "recorded" are the results of Excel in the repository
/// DnaCalc/DnaCalc.
/// </summary>
[TestFixture]
[SetCulture("en-US")]
public class ArrayConstantTests
{
    [TestCase("SUM(LEN({\"a\",\"bb\"}))", "3")]
    [TestCase("SUM(COUNTIF(A1:A3,{10,20}))", "2")]
    [TestCase("SUM(SUMIF(A1:A3,{10,20}))", "30")]
    [TestCase("SUM(LARGE(A1:A3,{1,2}))", "50")]
    [TestCase("SUM(MATCH({10,20},A1:A3,0))", "3")]
    [TestCase("SUM(XLOOKUP({10,20},A1:A3,A1:A3))", "30")]
    [TestCase("SUM(XLOOKUP({10;20},A1:A3,A1:A3,{0,0}))", "30")] // The argument if_not_found has no effect on the size
    [TestCase("SUM(XLOOKUP({10;20},A1:A3,A1:A3,D1:E1))", "30")]
    [TestCase("SUM(XLOOKUP({10,99},A1:A3,A1:A3,{5,6}))", "#VALUE!")]
    [TestCase("SUM(XLOOKUP({99,10},A1:A3,A1:A3,{5,6}))", "15")]
    [TestCase("SUM(XLOOKUP({10,99},A1:A3,A1:A3,{5}))", "15")]
    [TestCase("SUM(SWITCH({1,2},1,5,2,6))", "11")]
    [TestCase("SUM(LEN(SORT(B1:B3)))", "6")]
    [TestCase("SUM(LEN(B1:B3&{\"\",\"x\"}))", "5")] // The range is still the cell of the same row
    [TestCase("SUM(IFERROR({1,2},0))", "3")]
    [TestCase("SUM(IF({1,0},3,2))", "5")]
    [TestCase("SUM(IF({1,0},A1:A3,2))", "66")]
    [TestCase("VLOOKUP(\"k2\",CHOOSE({1,2},B1:B3,A1:A3),2,FALSE)", "20")]
    [TestCase("VLOOKUP(\"k2\",IF({1,0},B1:B3,A1:A3),2,FALSE)", "20")]
    [TestCase("MEDIAN(CHOOSE({1},\"x\"),CHOOSE({1,2},\"x\",2),8)", "5")] // recorded
    [TestCase("MATCH(\"b\",CHOOSE({1,2},\"a\",\"b\"),1)", "2")]
    [Issue("384")]
    public void Function_gives_a_value_for_each_item_of_an_array_constant(string formula, string expected)
    {
        Assert.AreEqual(expected, Calculate(formula));
    }

    [TestCase("LEN({\"a\",\"bb\"})", "1")]
    [TestCase("COUNTIF(A1:A3,{10,20,40})", "1")]
    [TestCase("CHOOSE({2,1},3,4)", "4")]
    [TestCase("XLOOKUP({1,2;3,4},{2,4,6,8},{20,40,60,80},{\"NF\",\"ignored\"})", "NF")] // recorded
    [Issue("384")]
    public void Cell_shows_only_the_first_item(string formula, string expected)
    {
        Assert.AreEqual(expected, Calculate(formula));
    }

    // Recorded with different cells
    [TestCase("SUM(OFFSET(A1,{0,1,2},0))", "10")]
    [TestCase("SUM(OFFSET(A1,{0;1},0,2))", "30")]
    [TestCase("SUM(OFFSET(A1,{0,1,2},0)*1)", "10")]
    [TestCase("COUNT(OFFSET(A1,{0,1,2},0))", "1")]
    [TestCase("ISREF(OFFSET(A1,{0;1},0))", "TRUE")]
    [TestCase("SUM(INDEX(A1:A3,{1,2}))", "10")]
    [TestCase("SUM(INDIRECT({\"A1\",\"A2\",\"A3\"}))", "10")]
    [TestCase("SUM(INDIRECT({\"A1:A2\",\"A2:A3\"}))", "30")]
    [Issue("384")]
    public void Function_that_returns_a_reference_uses_only_the_first_item(string formula, string expected)
    {
        Assert.AreEqual(expected, Calculate(formula));
    }

    [Test]
    [Issue("384")]
    public void Range_in_an_argument_of_one_value_is_still_the_cell_of_the_same_row()
    {
        Assert.AreEqual("20", Calculate("SUM(ABS(A1:A3))"));
        Assert.AreEqual("40", Calculate("SUM(ABS(A1:A3)*{1,1})"));
    }

    [Test]
    [Issue("384")]
    public void EvaluateFormula_gives_all_items()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        Assert.AreEqual(new XLCellValue[,] { { 1, 2 } }, ws.EvaluateFormula("LEN({\"a\",\"bb\"})").Array);
        Assert.AreEqual(1, ws.Evaluate("LEN({\"a\",\"bb\"})"));
    }

    private static string Calculate(string formula)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new object[] { 10, 20, 30 });
        ws.Cell("B1").InsertData(new object[] { "k1", "k2", "k3" });
        ws.Cell("D2").FormulaA1 = formula;
        return ws.Cell("D2").Value.ToString(CultureInfo.InvariantCulture);
    }
}
