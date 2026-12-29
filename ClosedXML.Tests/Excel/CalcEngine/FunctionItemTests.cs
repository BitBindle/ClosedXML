using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

/// <summary>
/// Tests of a function as an item of an array.
/// </summary>
[TestFixture]
public class FunctionItemTests
{
    // A check workbook has these results of Excel. A file has #VALUE! for a cell with #CALC!, so it does not show which of the two errors
    // Excel has.
    [TestCase("INDEX(GROUPBY({\"a\";\"b\"},{1;2},VSTACK(HSTACK(SUM,MAX),HSTACK(\"S\",MIN)),0,0),1,3)", "#CALC!")]
    [TestCase("TYPE(INDEX(GROUPBY({\"a\";\"b\"},{1;2},VSTACK(HSTACK(SUM,MAX),HSTACK(\"S\",MIN)),0,0),1,3))", "128")]
    [TestCase("ISERROR(INDEX(GROUPBY({\"a\";\"b\"},{1;2},VSTACK(HSTACK(SUM,MAX),HSTACK(\"S\",MIN)),0,0),1,3))", "FALSE")]
    [TestCase("ISBLANK(INDEX(GROUPBY({\"a\";\"b\"},{1;2},VSTACK(HSTACK(SUM,MAX),HSTACK(\"S\",MIN)),0,0),1,3))", "FALSE")]
    [TestCase("ISTEXT(INDEX(GROUPBY({\"a\";\"b\"},{1;2},VSTACK(HSTACK(SUM,MAX),HSTACK(\"S\",MIN)),0,0),1,3))", "FALSE")]
    [TestCase("ISNUMBER(INDEX(GROUPBY({\"a\";\"b\"},{1;2},VSTACK(HSTACK(SUM,MAX),HSTACK(\"S\",MIN)),0,0),1,3))", "FALSE")]
    [TestCase("INDEX(GROUPBY({\"a\";\"b\"},{1;2},VSTACK(HSTACK(SUM,MAX),HSTACK(\"S\",MIN)),0,0),1,3)&\"|\"", "#VALUE!")]
    [TestCase("LEN(INDEX(GROUPBY({\"a\";\"b\"},{1;2},VSTACK(HSTACK(SUM,MAX),HSTACK(\"S\",MIN)),0,0),1,3))", "#VALUE!")]
    [TestCase("COUNTA(INDEX(GROUPBY({\"a\";\"b\"},{1;2},VSTACK(HSTACK(SUM,MAX),HSTACK(\"S\",MIN)),0,0),1,3))", "1")]
    [TestCase("LET(f,INDEX(GROUPBY({\"a\";\"b\"},{1;2},VSTACK(HSTACK(SUM,MAX),HSTACK(\"S\",MIN)),0,0),1,3),f(3,4))", "3")]
    [TestCase("ARRAYTOTEXT(GROUPBY({\"a\";\"b\"},{1;2},VSTACK(HSTACK(SUM,MAX),HSTACK(\"S\",MIN)),0,0),1)", "{\"\",\"S\",\"MIN\";\"a\",1,1;\"b\",2,2}")]
    [TestCase("LET(f,INDEX(HSTACK(SUM,MAX),1,2),f(2,3))", "3")]
    [TestCase("TYPE(INDEX(HSTACK(SUM,MAX),1,2))", "128")]
    [TestCase("LET(f,XLOOKUP(2,{1,2},HSTACK(SUM,MAX)),f(2,3))", "3")]
    [TestCase("TYPE(HSTACK(SUM,MAX))", "64")]
    [TestCase("COLUMNS(HSTACK(SUM,MAX))", "2")]
    [TestCase("LET(f,HSTACK(SUM,MAX),ARRAYTOTEXT(GROUPBY({\"a\";\"b\"},{1;2},f,0,0),1))", "{\"\",\"SUM\",\"MAX\";\"a\",1,1;\"b\",2,2}")]
    [TestCase("ARRAYTOTEXT(GROUPBY({\"a\";\"b\"},{1;2},IF(TRUE,HSTACK(SUM,MAX)),0,0),1)", "{\"\",\"SUM\",\"MAX\";\"a\",1,1;\"b\",2,2}")]
    [Issue("510")]
    public void Item_of_an_array_is_the_function(string formula, string expected)
    {
        Assert.AreEqual(expected, Calculate(formula));
        Assert.AreEqual(expected, CalculateNormal(formula));
    }

    // A check workbook has the result of Excel for a normal formula.
    [Test]
    [Issue("510")]
    public void Array_with_functions_is_not_an_error()
    {
        Assert.AreEqual("FALSE", CalculateNormal("ISERROR(HSTACK(SUM,MAX))"));
        Assert.AreEqual("FALSE|FALSE", Calculate("ISERROR(HSTACK(SUM,MAX))"));
    }

    // These results are not recorded.
    [TestCase("HSTACK(1,SUM)", "1|#CALC!")]
    [TestCase("ISERROR(HSTACK(SUM,{#N/A,1}))", "FALSE|TRUE|FALSE")]
    [TestCase("LEN(HSTACK(SUM,12))", "#VALUE!|2")]
    [TestCase("TAKE(HSTACK(SUM,MAX),1,-1)(2,3)", "3")]
    [TestCase("TYPE(VLOOKUP(2,HSTACK({1;2},VSTACK(SUM,MAX)),2,FALSE))", "128")]
    [TestCase("MAP(HSTACK(SUM,MAX),LAMBDA(f,f(2,3)))", "5|3")]
    [TestCase("LET(f,INDEX(HSTACK(1,LAMBDA(x,x+1)),2),f(2))", "3")]
    [TestCase("ISERROR(TAKE(HSTACK(SUM,MAX),1,1))", "FALSE")]
    [TestCase("SUM(HSTACK(SUM,1))", "#CALC!")]
    [TestCase("MAX(HSTACK(SUM,1))", "#CALC!")]
    [TestCase("AND(HSTACK(SUM,TRUE))", "#CALC!")]
    [TestCase("SUMPRODUCT(HSTACK(SUM,1))", "#CALC!")]
    [TestCase("SUMPRODUCT(HSTACK(2,3))", "5")]
    [TestCase("COUNTIF(HSTACK(SUM,1,2),1)", "#VALUE!")]
    [TestCase("MAX(HSTACK(SUM,GROUPBY({\"a\"},{1},LAMBDA(x,{1,2}),0,0)))", "#CALC!")]
    [TestCase("MAX(HSTACK(SUM,1),GROUPBY({\"a\"},{1},LAMBDA(x,{1,2}),0,0))", "#CALC!")]
    [TestCase("MAX(GROUPBY({\"a\"},{1},LAMBDA(x,{1,2}),0,0),HSTACK(SUM,1))", "#CALC!")]
    [TestCase("MAX(GROUPBY({\"a\"},{1},LAMBDA(x,{1,2}),0,0))", "#N/A")]
    [TestCase("T.TEST({1,2,4,7},HSTACK(SUM,2,3,9),2,1)", "#CALC!")]
    [TestCase("T.TEST({1,2,4,7},HSTACK(SUM,2,3,9),2,2)", "#CALC!")]
    [TestCase("AGGREGATE(14,4,HSTACK(SUM,1,2),1)", "#CALC!")]
    [TestCase("AGGREGATE(14,6,HSTACK(SUM,1,2),1)", "2")]
    [TestCase("GROUPBY(VSTACK(SUM,MAX,1),{1;2;3},SUM,0,0)", "1|3;#CALC!|3")]
    [TestCase("LET(h,HSTACK(ROW,MAX),MAP(A1:A3,LAMBDA(x,MAP(x,TAKE(h,1,1),_xleta.MAP))))", "1;2;3")]
    [TestCase("LET(h,HSTACK(ROW,MAX),MAP(A1:A3,LAMBDA(x,MAP(x,TAKE(h,1,1),MAP))))", "1;2;3")]
    [TestCase("IFERROR(HSTACK(SUM,MAX),\"x\")", "#CALC!|#CALC!")]
    [TestCase("IFERROR(HSTACK(SUM,MAX),{\"x\";\"y\"})", "#CALC!|#CALC!;#CALC!|#CALC!")]
    [TestCase("IFERROR(VSTACK(SUM,MAX),{\"x\",\"y\"})", "#CALC!|#CALC!;#CALC!|#CALC!")]
    [TestCase("IFERROR(HSTACK(SUM,MAX),{\"x\",\"y\",\"z\"})", "#CALC!|#CALC!|z")]
    [TestCase("MAP({1,2},HSTACK(LAMBDA(x,x+1),ABS),MAP)", "2|2")]
    [TestCase("MAP({4},CHOOSECOLS(HSTACK(SUM,ABS),2))", "4")]
    [TestCase("LET(g,GROUPBY,g({\"a\";\"b\"},{1;2},HSTACK(SUM,MAX),0,0))", "|SUM|MAX;a|1|1;b|2|2")]
    [TestCase("GROUPBY({\"a\";\"b\"},{1;2},CHOOSECOLS(HSTACK(SUM,MAX,COUNT),1,3),0,0)", "|SUM|COUNT;a|1|1;b|2|1")]
    [TestCase("GROUPBY({\"a\";\"b\"},{1;2},VSTACK(HSTACK(SUM,MAX),HSTACK(\"S\",MIN)),0,0)", "|S|#CALC!;a|1|1;b|2|2")]
    [TestCase("TYPE(INDEX(GROUPBY({\"a\";\"b\"},{1;2},HSTACK(VSTACK(SUM,MAX),VSTACK(\"S\",MIN)),0,0),2,2))", "128")]
    [TestCase("TYPE(INDEX(PIVOTBY({\"a\";\"b\"},{\"u\";\"u\"},{1;2},VSTACK(HSTACK(SUM,MAX),HSTACK(\"S\",MIN)),0,0,,0),2,3))", "128")]
    [Issue("510")]
    public void Functions_that_move_items_keep_the_function(string formula, string expected)
    {
        Assert.AreEqual(expected, Calculate(formula));
    }

    // The result is not recorded. An array of references without a function keeps its first error.
    [Test]
    [Issue("510")]
    public void Array_of_invalid_references_is_not_a_table_of_functions()
    {
        Assert.AreEqual("#REF!", CalculateNormal("GROUPBY(1,1,OFFSET(A1,{-1;-2},0))"));
    }

    [Test]
    [Issue("510")]
    public void Function_from_an_array_reads_changed_cells()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new[] { 1, 2, 3 });
        ws.Cell("C1").FormulaA1 = "INDEX(HSTACK(SUM,MAX),1,2)(A1:A3)";
        ws.Cell("C2").FormulaA1 = "INDEX(HSTACK(INDIRECT,MAX),1,1)(\"A3\")";
        ws.Cell("C3").FormulaA1 = "INDEX(HSTACK(LAMBDA(x,SUM(A1:A3)*x),MAX),1,1)(2)";
        ws.Cell("C4").FormulaA1 = "REDUCE(5,HSTACK(LAMBDA(x,x+A3),LAMBDA(x,x*2)),MAP)";
        Assert.AreEqual(3, ws.Cell("C1").Value);
        Assert.AreEqual(3, ws.Cell("C2").Value);
        Assert.AreEqual(12, ws.Cell("C3").Value);
        Assert.AreEqual(16, ws.Cell("C4").Value);

        ws.Cell("A3").Value = 7;
        Assert.AreEqual(7, ws.Cell("C1").Value);
        Assert.AreEqual(7, ws.Cell("C2").Value);
        Assert.AreEqual(20, ws.Cell("C3").Value);
        Assert.AreEqual(24, ws.Cell("C4").Value);
    }

    private static string Calculate(string formula)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("K20").SetDynamicFormulaA1(formula);
        ws.RecalculateAllFormulas();
        return SpilledText.Get(ws, "K20");
    }

    private static string CalculateNormal(string formula)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("K20").FormulaA1 = formula;
        ws.RecalculateAllFormulas();
        return SpilledText.Get(ws, "K20");
    }
}
