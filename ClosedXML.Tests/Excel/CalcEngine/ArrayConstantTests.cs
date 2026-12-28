using System;
using System.Globalization;
using System.Linq;
using System.Threading;
using ClosedXML.Excel;
using ClosedXML.Excel.Exceptions;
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

    // The formula is in the row 5, so A4:A6 has a cell in this row and Z1:Z2 has not. The cells Z1:Z2 are blank.
    // The recorded results of a check workbook for Excel for Windows
    [TestCase("CHOOSE({1;1},Z1:Z2)&\"|\"", "#VALUE!")]
    [TestCase("CHOOSE({1;2},,1)&\"|\"", "0|")]
    [TestCase("ISBLANK(CHOOSE({1;1},Z1:Z2))", "FALSE")]
    [TestCase("TRIMRANGE(CHOOSE({1},Z1:Z2))", "0")]
    // These results are not recorded.
    [TestCase("CHOOSE({1;1},Z1:Z2)", "#VALUE!")]
    [TestCase("CHOOSE({1;1},A4:A6)", "50")]
    [TestCase("CHOOSE({1;1},A4:A6)&\"|\"", "50|")]
    [TestCase("SUM(CHOOSE({1;2},A4:A6,7)*2)", "114")]
    [TestCase("SUM(LEN(CHOOSE({1;2},A4:A6,7)))", "3")]
    [TestCase("-CHOOSE({1,2},A4:A6,A1:A3)", "-50")]
    [TestCase("CHOOSE({2,1},Z1:Z2,5)&\"|\"", "5|")]
    [TestCase("IF(TRUE,CHOOSE({1;1},Z1:Z2))&\"|\"", "#VALUE!")]
    [TestCase("@CHOOSE({1;1},Z1:Z2)", "#VALUE!")]
    [TestCase("@CHOOSE({1;1},A4:A6)", "50")]
    [TestCase("CHOOSE({1;1},CHOOSE({1;1},Z1:Z2))&\"|\"", "#VALUE!")]
    [TestCase("CHOOSE(1,CHOOSE({1;1},A4:A6))&\"|\"", "50|")]
    [TestCase("LET(x,CHOOSE({1;1},Z1:Z2),x&\"|\")", "#VALUE!")]
    [TestCase("LAMBDA(x,x&\"|\")(CHOOSE({1;1},Z1:Z2))", "#VALUE!")]
    [TestCase("LAMBDA(x,SUM(x))(CHOOSE({1;1},A1:A2))", "30")]
    [TestCase("LET(x,CHOOSE({1;1},A4:A5),VSTACK(x))", "40")]
    [TestCase("LET(x,CHOOSE({1;1},A4:A5),TAKE(x,2))", "40")]
    [TestCase("LET(x,CHOOSE({1;1},A4:A5),DROP(x,0))", "40")]
    [TestCase("LET(x,CHOOSE({1;1},A4:A5),EXPAND(x,2))", "40")]
    [TestCase("LET(x,CHOOSE({1;1},A4:A5),TRIMRANGE(x))", "40")]
    [TestCase("LET(x,CHOOSE({1;1},A4:A5),INDEX(x,0))", "40")]
    [TestCase("LET(x,CHOOSE({1;1},A4:A5),FILTER({1;2},{0;0},x))", "40")]
    [TestCase("LAMBDA(x,TAKE(x,2)&\"|\")(CHOOSE({1;1},A4:A5))", "40|")]
    [TestCase("LET(x,CHOOSE({1;1},A4:A5),IF(TRUE,x))", "50")]
    [TestCase("LET(x,CHOOSE({1;1},A4:A5),SWITCH(1,2,3,x))", "50")]
    [TestCase("LET(x,CHOOSE({1;1},A4:A5),IFS(TRUE,x))", "50")]
    [TestCase("LET(x,CHOOSE({1;1},A4:A5),SUM(x))", "90")]
    [TestCase("LET(x,CHOOSE({1;1},A4:A5),SUM(x*1))", "100")]
    [TestCase("LET(x,CHOOSE({1;1},A4:A5),SUMPRODUCT(x*1))", "90")]
    [TestCase("SUM(CHOOSE(SEQUENCE(1,65),A:A))", "#NUM!")]
    [TestCase("LET(x,CHOOSE(SEQUENCE(1,65),A:A),ROWS(x))", "#NUM!")]
    [TestCase("CHOOSE(SEQUENCE(1,65),A:A)&\"|\"", "50|")]
    [TestCase("SUM(TRANSPOSE(CHOOSE({1;1},A4:A6)))", "100")]
    [TestCase("SUM(TRANSPOSE(CHOOSE({1;1},Z1:Z2)))", "#VALUE!")]
    [TestCase("CHOOSE({1;1},A1)&\"|\"", "10|")]
    [TestCase("CHOOSE({1;1},{7;8})&\"|\"", "7|")]
    [TestCase("CHOOSE(1,Z1:Z2)&\"|\"", "#VALUE!")]
    [TestCase("SUM(CHOOSE({1;1},A1:A2))", "30")]
    [TestCase("SUMPRODUCT(CHOOSE({1;1},A1:A2)*1)", "30")]
    [TestCase("SUMPRODUCT(CHOOSE({1,2},A1:A2,A2:A3)*1)", "80")]
    [Issue("500")]
    public void Choose_with_an_array_intersects_ranges_only_for_one_value(string formula, string expected)
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);
        ws.Cell("A4").Value = 40;
        ws.Cell("A5").Value = 50;
        ws.Cell("A6").Value = 60;
        ws.Cell("F5").FormulaA1 = formula;
        Assert.AreEqual(expected, ws.Cell("F5").Value.ToString(CultureInfo.InvariantCulture));
    }

    [Test]
    [Issue("500")]
    public void Choose_with_an_array_uses_all_items_of_a_range_in_a_dynamic_array_formula()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);

        // Recorded in a check workbook for Excel for Windows
        ws.Cell("H5").SetDynamicFormulaA1("CHOOSE({1;1},Z1:Z2)&\"|\"");
        Assert.AreEqual("0|", ws.Cell("H5").Value);
        Assert.AreEqual("0|", ws.Cell("H6").Value);
        ws.Cell("F5").SetDynamicFormulaA1("CHOOSE({1;1},A2:A3)&\"|\"");
        Assert.AreEqual("20|", ws.Cell("F5").Value);
        Assert.AreEqual("30|", ws.Cell("F6").Value);
    }

    [TestCase("CHOOSE({1;1},A:A)&\"|\"", "2|")]
    [TestCase("LEN(CHOOSE({1;1},A:A))", "1")]
    [TestCase("IF(TRUE,CHOOSE({1;1},A:A))&\"|\"", "2|")]
    [TestCase("CHOOSE({1;1},A:A)", "2")]
    [Issue("500")]
    public void Choose_with_an_array_does_not_read_the_items_that_the_result_does_not_use(string formula, string expected)
    {
        // An array for the items of the column needs more memory than the limit.
        using var wb = new XLWorkbook(new LoadOptions { MaxCalculationMemoryBytes = 10_000 });
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(Enumerable.Range(1, 5000));
        ws.Cell("F2").FormulaA1 = formula;
        Assert.AreEqual(expected, ws.Cell("F2").Value.ToString(CultureInfo.InvariantCulture));

        ws.Cell("F3").FormulaA1 = "SUM(CHOOSE({1;1},A:A))";
        Assert.Throws<LimitExceededException>(() => _ = ws.Cell("F3").Value);
    }

    [Test]
    [Issue("500")]
    public void Many_nested_calls_of_choose_need_little_stack()
    {
        // The lambdas make 8 000 calls of CHOOSE with the result of the call before. A stack overflow stops the process.
        var formula = $"LET(f,LAMBDA(a,{Repeat("CHOOSE({1;1},")}),g,LAMBDA(a,{Repeat("f(")}),{Repeat("g(").Replace("a)", "A4:A6)", StringComparison.Ordinal)}&\"|\")";
        XLCellValue result = Blank.Value;
        var thread = new Thread(() =>
        {
            using var wb = new XLWorkbook();
            var ws = CreateSheet(wb);
            ws.Cell("A5").Value = 50;
            ws.Cell("F5").FormulaA1 = formula;
            result = ws.Cell("F5").Value;
        }, 1024 * 1024);
        thread.Start();
        thread.Join();
        Assert.AreEqual("50|", result);

        static string Repeat(string call) => string.Concat(Enumerable.Repeat(call, 20)) + "a" + new string(')', 20);
    }

    [Test]
    [Issue("500")]
    public void Evaluation_without_intersection_of_the_result_gives_all_items_of_the_ranges()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);
        CollectionAssert.AreEqual(
            new XLCellValue[,] { { 10, "k1" }, { 20, "k2" }, { 30, "k3" } },
            ws.EvaluateFormula("CHOOSE({1,2},$A$1:$A$3,$B$1:$B$3)", "D20").Array);
        Assert.AreEqual(XLError.IncompatibleValue, ws.Evaluate("CHOOSE({1,2},$A$1:$A$3,$B$1:$B$3)", "D20"));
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
        var ws = CreateSheet(wb);
        ws.Cell("D2").FormulaA1 = formula;
        return ws.Cell("D2").Value.ToString(CultureInfo.InvariantCulture);
    }

    private static IXLWorksheet CreateSheet(XLWorkbook wb)
    {
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new object[] { 10, 20, 30 });
        ws.Cell("B1").InsertData(new object[] { "k1", "k2", "k3" });
        return ws;
    }
}
