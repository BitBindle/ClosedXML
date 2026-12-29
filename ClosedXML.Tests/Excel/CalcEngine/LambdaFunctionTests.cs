using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Threading;
using ClosedXML.Excel;
using ClosedXML.Excel.CalcEngine.Visitors;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

[TestFixture]
[SetCulture("en-US")]
[Issue("20")]
public class LambdaFunctionTests
{
    // The examples of the Microsoft pages of the functions.
    [TestCase("MAP(E1:G2,LAMBDA(a,IF(a>4,a*a,a)))", "1|2|3;4|25|36")]
    [TestCase("MAP(H1:H3,I1:I3,LAMBDA(a,b,AND(a,b)))", "TRUE;FALSE;FALSE")]
    [TestCase("REDUCE(,E1:G2,LAMBDA(a,b,a+b^2))", "91")]
    [TestCase("REDUCE(1,E1:G2,LAMBDA(a,b,IF(b>3,a*b,a)))", "120")]
    [TestCase("REDUCE(0,E1:G2,LAMBDA(a,b,IF(ISEVEN(b),1+a,a)))", "3")]
    [TestCase("SCAN(1,E1:G2,LAMBDA(a,b,a*b))", "1|2|6;24|120|720")]
    [TestCase("SCAN(\"\",{\"a\",\"b\",\"c\";\"d\",\"e\",\"f\"},LAMBDA(a,b,a&b))", "a|ab|abc;abcd|abcde|abcdef")]
    [TestCase("BYROW(E1:G2,LAMBDA(array,MAX(array)))", "3;6")]
    [TestCase("BYCOL(E1:G2,LAMBDA(array,MAX(array)))", "4|5|6")]
    [TestCase("BYROW(E1:G2,LAMBDA(array,SUMSQ(array)))", "14;77")]
    [TestCase("BYCOL(E1:G2,LAMBDA(array,SUMSQ(array)))", "17|29|45")]
    [TestCase("MAKEARRAY(2,3,LAMBDA(r,c,r*c))", "1|2|3;2|4|6")]
    public void Result_is_same_as_in_documentation(string formula, string expected)
    {
        Assert.AreEqual(expected, Calculate(formula));
    }

    [TestCase("MAP(A1:A4,A1:A2,LAMBDA(x,y,x+y))", "2;4;#N/A;#N/A")]
    [TestCase("MAP({1,2},{10;20},LAMBDA(x,y,x+y))", "11|#N/A;#N/A|#N/A")]
    [TestCase("MAP(5,LAMBDA(x,x+1))", "6")]
    [TestCase("MAP(1/0,LAMBDA(x,1))", "1")]
    [TestCase("MAP({1,2},SUM)", "1|2")]
    [TestCase("MAP(A1:A2,LAMBDA(x,A1:A2))", "#CALC!")]
    [TestCase("MAP(A1:A2,LAMBDA(x,SEQUENCE(1)))", "1;1")]
    [TestCase("MAP(A1:A2,LAMBDA(x,LAMBDA(y,y)))", "#CALC!")]
    [TestCase("MAP(A1:A2,LAMBDA(x,y,x))", "#VALUE!")]
    [TestCase("MAP(A1:A2,Z9)", "#VALUE!")]
    // Each criterion needs a range.
    [TestCase("MAP(A1:A2,A1:A2,A1:A2,COUNTIFS)", "#VALUE!")]
    [TestCase("MAP(A1:A2,A1:A2,A1:A2,A1:A2,SUMIFS)", "#VALUE!")]
    [TestCase("MAP(FALSE,1,TRUE,IFS)", "#VALUE!")]
    [TestCase("LET(f,_xleta.COUNTIFS,f(A1,1,A2))", "#VALUE!")]
    [TestCase("LET(f,_xleta.COUNTIFS,f(A1,A1))", "1")]
    // The parameters of LAMBDA and LET are names, so a call with values is not possible.
    [TestCase("MAP(A1:A2,LAMBDA)", "#VALUE!")]
    [TestCase("MAP(1,2,3,LET)", "#VALUE!")]
    [TestCase("REDUCE(0,A1:A2,LAMBDA)", "#VALUE!")]
    [TestCase("GROUPBY(A1:A2,A1:A2,LAMBDA)", "#NAME?")]
    [TestCase("MAP((A1,A2),LAMBDA(x,x))", "#VALUE!")]
    [TestCase("MAP(A3:A5,LAMBDA(x,ISBLANK(x)))", "FALSE;FALSE;TRUE")]
    [TestCase("MAP(A3:A5,LAMBDA(x,x))", "3;4;0")]
    [TestCase("MAP(A1:A3,LAMBDA(x,1/(x-2)))", "-1;#DIV/0!;1")]
    [TestCase("MAP(A2:A3,LAMBDA(x,ROW(x)+SUM(OFFSET(x,-1,0))))", "3;5")]
    [TestCase("MAP(A1:A3,LAMBDA(x,SUM(A1:x)))", "1;3;6")]
    [TestCase("LET(k,10,MAP(A1:A2,LAMBDA(x,x*k)))", "10;20")]
    [TestCase("LET(f,LAMBDA(x,x+1),MAP(A1:A2,f))", "2;3")]
    [TestCase("MAP({1,2},Double)", "2|4")]
    [TestCase("BYROW(E1:G2,LAMBDA(r,r))", "#CALC!")]
    [TestCase("BYROW(E1:G2,LAMBDA(r,SUM(MAP(r,LAMBDA(x,x*x)))))", "14;77")]
    [TestCase("BYROW(E1:G2,SUM)", "6;15")]
    [TestCase("BYROW(E1:G2,TRANSPOSE)", "#CALC!")] // Excel 16 for Windows
    [TestCase("BYCOL(E1:G2,LAMBDA(c,ROWS(c)&COLUMNS(c)))", "21|21|21")]
    [TestCase("BYROW(NA(),LAMBDA(x,1))", "1")]
    [TestCase("BYROW((A1,A2),SUM)", "#VALUE!")]
    [TestCase("REDUCE(\"\",A1:A4,LAMBDA(a,b,VSTACK(a,b)))", ";1;2;3;4")]
    [TestCase("REDUCE(1,A1:A4,LAMBDA(a,b,NA()))", "#N/A")]
    [TestCase("REDUCE(1/0,A1:A2,LAMBDA(a,b,b))", "2")]
    [TestCase("REDUCE(1,A1:A4,LAMBDA(a,a))", "#VALUE!")]
    [TestCase("SCAN(0,A1:A4,SUM)", "1;3;6;10")]
    [TestCase("SCAN(,A1:A4,LAMBDA(a,b,a+b))", "1;3;6;10")]
    [TestCase("SCAN(0,A1:A2,LAMBDA(a,b,A1:A2))", "#CALC!")]
    [TestCase("MAKEARRAY(2,2,LAMBDA(r,c,A1:A2))", "#CALC!")]
    [TestCase("MAKEARRAY(2.9,1,LAMBDA(r,c,r))", "1;2")]
    [TestCase("MAKEARRAY(0,3,LAMBDA(r,c,1))", "#VALUE!")]
    [TestCase("MAKEARRAY(\"x\",3,LAMBDA(r,c,1))", "#VALUE!")]
    [TestCase("MAKEARRAY(NA(),3,LAMBDA(r,c,1))", "#N/A")]
    [TestCase("MAKEARRAY(1048577,1,LAMBDA(r,c,1))", "#NUM!")]
    [TestCase("MAKEARRAY(1048576,17,LAMBDA(r,c,1))", "#NUM!")]
    [TestCase("SUM(MAP(1:1048576,LAMBDA(x,1)))", "#NUM!")]
    [TestCase("LAMBDA(x,[y],IF(ISOMITTED(y),\"no\",x+y))(1)", "no")]
    [TestCase("LAMBDA(x,[y],IF(ISOMITTED(y),\"no\",x+y))(1,)", "no")]
    [TestCase("LAMBDA(x,[y],IF(ISOMITTED(y),\"no\",x+y))(1,2)", "3")]
    [TestCase("LAMBDA(x,[y],x)()", "#VALUE!")]
    [TestCase("LAMBDA(x,[y],x)(1,2,3)", "#VALUE!")]
    [TestCase("LAMBDA([x],y,1)(1,2)", "#VALUE!")]
    [TestCase("LAMBDA(x,ISOMITTED(x))(A9)", "FALSE")]
    [TestCase("ISOMITTED(1)", "FALSE")]
    public void Function_gives_result(string formula, string expected)
    {
        Assert.AreEqual(expected, Calculate(formula));
    }

    [Issue("338")]
    [TestCase("LET(f,ABS,f(-2))", "2")]
    [TestCase("LET(f,ABS,g,f,g(-2)+f(-3))", "5")]
    [TestCase("LET(f,IF(A1=1,SUM,MAX),f(4,5))", "9")]
    [TestCase("LET(f,LET(g,MAX,g),f(1,2))", "2")]
    [TestCase("LET(f,SUM,BYROW(E1:G2,f))", "6;15")]
    [TestCase("CHOOSE(2,SUM,ABS)(-5)", "5")]
    [TestCase("IF(A1=2,SUM,MAX)(4,5)", "5")]
    [TestCase("LAMBDA(f,x,f(x))(ABS,-2)", "2")]
    [TestCase("LAMBDA(f,x,f(x))(ABS)", "#VALUE!")]
    public void Name_of_function_is_a_value_that_the_formula_calls(string formula, string expected)
    {
        Assert.AreEqual(expected, Calculate(formula));
    }

    [Issue("338")]
    [Test]
    public void Set_of_formula_with_nested_names_visits_each_name_one_time()
    {
        // Two visits of each level would need 2^60 visits.
        var formula = "ABS";
        for (var i = 0; i < 60; ++i)
            formula = $"LET(f,{formula},f)";

        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").FormulaA1 = $"LET(f,{formula},f(-2))";
        Assert.That(ws.Cell("A1").FormulaA1, Does.Contain("_xlpm.f,ABS"));
    }

    [TestCase("SUM(MAP(A:A,LAMBDA(x,x*2)))", 20)]
    [TestCase("SUM(MAP(A:A,LAMBDA(x,x+1)))", 1048586)]
    [TestCase("SUM(MAP(A:B,LAMBDA(x,IF(ISBLANK(x),1,0))))", 2097148)]
    [TestCase("COUNT(MAP(A:B,A:A,LAMBDA(x,y,x+y+1)))", 1048576)]
    [TestCase("REDUCE(0,A:A,LAMBDA(a,b,a+b))", 10)]
    [TestCase("MAX(SCAN(0,A:A,LAMBDA(a,b,a+b)))", 10)]
    [TestCase("SUM(BYROW(A:G,LAMBDA(r,SUM(r))))", 31)]
    [TestCase("SUM(BYROW(A:G,SUM))", 31)]
    [TestCase("SUM(BYROW(A:G,LAMBDA(r,SUM(BYCOL(r,SUM)))))", 31)]
    [TestCase("SUM(BYCOL(1:1048576,LAMBDA(c,COUNT(c))))", 10)]
    [TestCase("SUM(MAP(A:A,LAMBDA(x,ROW(x))))", 549756338176)]
    public void Full_columns_are_fast(string formula, double expected)
    {
        using var wb = new XLWorkbook();
        CreateSheet(wb);
        var other = wb.AddWorksheet();
        other.Cell("A1").FormulaA1 = formula.Replace("(A:", "(Sheet1!A:").Replace(",A:", ",Sheet1!A:").Replace("1:1048576", "Sheet1!1:1048576");
        var watch = Stopwatch.StartNew();
        Assert.AreEqual(expected, other.Cell("A1").Value);
        Assert.That(watch.Elapsed, Is.LessThan(TimeSpan.FromSeconds(30)));
    }

    [TestCase("SUM(MAP(SEQUENCE(1048576,16),LAMBDA(x,x+1)))")]
    [TestCase("REDUCE(0,SEQUENCE(1048576,16),LAMBDA(a,b,a+b))")]
    [TestCase("SUM(SCAN(0,SEQUENCE(1048576,16),LAMBDA(a,b,a+b)))")]
    [TestCase("SUM(BYROW(SEQUENCE(1048576,16),SUM))")]
    [TestCase("SUM(MAKEARRAY(1048576,16,LAMBDA(r,c,r)))")]
    public void Cancellation_stops_function(string formula)
    {
        using var cts = new CancellationTokenSource();
        using var wb = new XLWorkbook(new LoadOptions { CancellationToken = cts.Token });
        wb.AddWorksheet().Cell("A1").FormulaA1 = formula;
        cts.CancelAfter(TimeSpan.FromMilliseconds(200));
        var watch = Stopwatch.StartNew();
        Assert.Throws<OperationCanceledException>(() => wb.RecalculateAllFormulas(new List<IXLCell>()));
        Assert.That(watch.Elapsed, Is.LessThan(TimeSpan.FromSeconds(20)));
    }

    [Test]
    public void Many_calls_do_not_use_more_stack()
    {
        Assert.AreEqual("5000050000", Calculate("REDUCE(0,SEQUENCE(100000),LAMBDA(a,b,a+b))"));
    }

    // The functions calculate one blank cell for all blank cells, unless the lambda depends on the position of the cell.
    [TestCase("SUM(MAP(A1:A100,LAMBDA(x,ROW(x))))", "5050")]
    [TestCase("SUM(MAP(A1:A100,LAMBDA(x,-ROW(x)%)))", "-50.5")]
    [TestCase("SUM(MAP(A1:A100,LAMBDA(x,LET(y,ROW(x),y+1))))", "5150")]
    [TestCase("SUM(MAP(A1:A100,LAMBDA(x,LET(y,x+1,y*2))))", "220")]
    [TestCase("SUM(MAP(A1:A100,LAMBDA(x,LAMBDA(y,ROW(y))(x))))", "5050")]
    [TestCase("SUM(MAP(A1:A100,LAMBDA(x,SUM({1,2},x,A$1:A$2))))", "610")]
    [TestCase("LET(f,LAMBDA(y,ROW(y)),SUM(MAP(A1:A100,LAMBDA(x,f(x)))))", "5050")]
    [TestCase("LET(f,LAMBDA(y,ROW(y)),SUM(MAP(A1:A100,f)))", "5050")]
    [TestCase("LET(k,3,SUM(MAP(A1:A100,LAMBDA(x,x+k))))", "310")]
    [TestCase("SUM(MAP(A1:A100,GetRow))", "5050")]
    [TestCase("SUM(MAP(A1:A100,LAMBDA(x,GetRow(x))))", "5050")]
    [TestCase("SUM(MAP(A1:A100,LAMBDA(x,SUM(A$1:x))))", "980")]
    [TestCase("SUM(MAP(A1:A100,LAMBDA(x,SUM(MAP(x,LAMBDA(y,ROW(y)))))))", "5050")]
    [TestCase("SUM(MAP(A1:A100,LAMBDA(x,SUM(MAP(x,LAMBDA(y,y+1))))))", "110")]
    [TestCase("SUM(MAP(A1:A100,LAMBDA(x,SUM(BYROW(x,SUM)))))", "10")]
    [TestCase("SUM(MAP(A1:A100,LAMBDA(x,SUM(BYROW(x,_xleta.SUM)))))", "10")]
    [TestCase("SUM(MAP(A1:A100,LAMBDA(x,LAMBDA(g,SUM(MAP(x,g)))(LAMBDA(y,ROW(y))))))", "5050")]
    [TestCase("SUM(BYROW(A1:B100,ROW))", "5050")]
    [TestCase("SUM(SCAN(0,A1:A100,LAMBDA(a,b,a+ROW(b))))", "171700")]
    [TestCase("SUM(--SCAN(TRUE,A1:A100,LAMBDA(a,b,AND(a,b>0))))", "4")]
    [TestCase("SUM(LEN(SCAN(\"\",A1:A100,LAMBDA(a,b,a&b))))", "394")]
    [TestCase("SUM(--ISERROR(SCAN(0,A1:A100,LAMBDA(a,b,1/(b*0+a)))))", "100")]
    [TestCase("SUM(--ISNUMBER(SCAN(0,A1:A100,LAMBDA(a,b,IF(b,a,\"\")))))", "4")]
    [TestCase("ROWS(UNIQUE(MAP(A1:A100,LAMBDA(x,RAND()))))", "100")]
    [TestCase("SUM(--ISREF(MAP(A1:A3,LAMBDA(x,x))))", "0")]
    [TestCase("SUM(MAP(A1:B100,SEQUENCE(100,2),LAMBDA(x,y,y)))", "20100")]
    [TestCase("SUM(IFERROR(MAP(A1:B100,A1:A100,LAMBDA(x,y,x+y+1)),1000))", "100120")]
    [TestCase("SUM(IFERROR(MAP(M1:Z2,M1:Z1,LAMBDA(x,y,x+y+1)),1000))", "14014")]
    [TestCase("REDUCE(5,A50:A100,LAMBDA(a,b,A1))", "1")]
    public void Lambda_for_blank_cells_has_correct_result(string formula, string expected)
    {
        Assert.AreEqual(expected, Calculate(formula));
    }

    // The result of a call can be a view of the array from the previous call.
    [TestCase("SUM(REDUCE(0,SEQUENCE(5000),LAMBDA(a,b,VSTACK(a,b))))", "12502500")]
    [TestCase("SUM(REDUCE({1,2},SEQUENCE(50000),LAMBDA(a,b,TRANSPOSE(a))))", "3")]
    [TestCase("SUM(REDUCE({1,2},SEQUENCE(50000),LAMBDA(a,b,a+1)))", "100003")]
    [TestCase("REDUCE(LAMBDA(x,x),SEQUENCE(50000),LAMBDA(a,b,LAMBDA(x,a(x)+1)))(1)", "#NUM!")]
    public void Result_of_many_calls_does_not_use_stack(string formula, string expected)
    {
        Assert.AreEqual(expected, Calculate(formula));
    }

    [Test]
    public void Lambda_that_calls_itself_too_deep_is_error()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        wb.DefinedNames.Add("Endless", "LAMBDA(x,SUM(MAP(x,LAMBDA(y,Endless(y)))))");
        ws.Cell("A1").FormulaA1 = "Endless(1)";
        Assert.AreEqual(XLError.NumberInvalid, ws.Cell("A1").Value);
    }

    [Test]
    public void Change_of_cell_that_lambda_reads_changes_result()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);
        wb.DefinedNames.Add("AddCell", "LAMBDA(x,x+Sheet1!$C$1)");
        ws.Cell("M1").FormulaA1 = "SUM(MAP(A1:A2,LAMBDA(x,x+C1)))";
        ws.Cell("M2").FormulaA1 = "SUM(MAP(A1:A2,AddCell))";
        ws.Cell("M3").FormulaA1 = "REDUCE(C1,A1:A2,LAMBDA(a,b,a+OFFSET(b,0,2)))";
        ws.Cell("M4").FormulaA1 = "SUM(BYROW(A1:C2,LAMBDA(r,MAX(r))))";
        ws.Cell("M5").FormulaA1 = "SUM(MAKEARRAY(2,1,LAMBDA(r,c,INDEX(A1:C2,r,3))))";
        CollectionAssert.AreEqual(new[] { 3, 3, 0, 3, 0 }, GetValues());

        ws.Cell("C1").Value = 10;
        CollectionAssert.AreEqual(new[] { 23, 23, 20, 12, 10 }, GetValues());

        ws.Cell("A2").Value = 20;
        CollectionAssert.AreEqual(new[] { 41, 41, 20, 30, 10 }, GetValues());

        ws.Row(1).InsertRowsAbove(1);
        ws.Cell("C2").Value = 0;
        CollectionAssert.AreEqual(new[] { 21, 21, 0, 21, 0 }, Enumerable.Range(2, 5).Select(row => (int)ws.Cell(row, 13).Value));

        IEnumerable<int> GetValues() => Enumerable.Range(1, 5).Select(row => (int)ws.Cell(row, 13).Value);
    }

    // Without an initial value, the first parameter is a reference to the first item. It can be the start of a range.
    [TestCase("REDUCE(,C1:C2,LAMBDA(x,y,SUM(A1:x)+y))", 4, 8)]
    [TestCase("SUM(SCAN(,C1:C2,LAMBDA(x,y,SUM(A1:x)+y)))", 5, 9)]
    [TestCase("LET(last,REDUCE(,C1:C2,LAMBDA(x,y,IF(y>5,y,x))),SUM(A1:last))", 3, 7)]
    [TestCase("REDUCE(A1,C1:C2,LAMBDA(x,y,IF(ROW(y)=1,D1,SUM(A1:x))))", 3, 7)]
    [TestCase("SUM(MAP(C1:C2,LAMBDA(x,SUM(A1:x))))", 7, 15)]
    [TestCase("SUM(MAP(C1:C2,A1:A2,LAMBDA(last,first,SUM(first:last))))", 4, 8)]
    [TestCase("SUM(BYROW(C1:C2,LAMBDA(x,SUM(A1:x))))", 7, 15)]
    [TestCase("BYCOL(C1:C2,LAMBDA(x,SUM(A1:x)))", 4, 8)]
    [TestCase("SUM(MAKEARRAY(2,1,LAMBDA(r,c,SUM(A1:INDEX(C1:C2,r)))))", 7, 15)]
    [TestCase("SUM(MAP(C1:C2,LAMBDA(x,INDEX(A1:C1,2))))", 2, 10)]
    public void Change_of_cell_between_reference_and_item_changes_result(string formula, double before, double after)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Range("A1:C1").Value = 1;
        ws.Cell("C2").Value = 1;
        ws.Cell("M1").FormulaA1 = formula;
        Assert.AreEqual(before, ws.Cell("M1").Value);

        ws.Cell("B1").Value = 5;
        Assert.AreEqual(after, ws.Cell("M1").Value);
    }

    // Only a valid name is an optional parameter. Other text in brackets is a column of a table.
    [TestCase("LAMBDA(x,[a b],x)(1)", "_xlfn.LAMBDA(_xlpm.x,[a b],_xlpm.x)(1)")]
    [TestCase("LAMBDA(x,[A1],x)(1)", "_xlfn.LAMBDA(_xlpm.x,[A1],_xlpm.x)(1)")]
    [TestCase("LAMBDA(x,[1a],x)(1)", "_xlfn.LAMBDA(_xlpm.x,[1a],_xlpm.x)(1)")]
    [TestCase("LAMBDA(x,[a+b],x)(1)", "_xlfn.LAMBDA(_xlpm.x,[a+b],_xlpm.x)(1)")]
    [TestCase("LAMBDA(x,[true],x)(1)", "_xlfn.LAMBDA(_xlpm.x,[true],_xlpm.x)(1)")]
    public void Text_in_brackets_that_is_not_name_is_not_parameter(string formula, string expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("M1").FormulaA1 = formula;
        Assert.AreEqual(expected, ws.Cell("M1").FormulaA1);
        Assert.AreEqual(XLError.IncompatibleValue, ws.Cell("M1").Value);
    }

    [Test]
    public void Blank_cell_after_change_has_value()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);
        ws.Cell("M1").FormulaA1 = "SUM(MAP(A:A,LAMBDA(x,IF(x=\"\",0,x))))";
        Assert.AreEqual(10, ws.Cell("M1").Value);

        ws.Cell("A1000").Value = 5;
        Assert.AreEqual(15, ws.Cell("M1").Value);
    }

    // Results that the repository DnaCalc/DnaCalc recorded in Excel for Windows.
    [TestCase("RATE", "#CALC!")]
    [TestCase("SUM(A1:A2)+RATE", "#VALUE!")]
    [TestCase("RATE*2", "#VALUE!")]
    [TestCase("SUM(RATE)", "#VALUE!")]
    [TestCase("RATE+1", "#VALUE!")]
    [TestCase("IFERROR(RATE,-1)", "#CALC!")]
    [TestCase("ISERROR(RATE)", "FALSE")]
    [TestCase("ERROR.TYPE(RATE)", "#N/A")]
    [TestCase("IF(A1>0,1,RATE)", "1")]
    [TestCase("-RATE", "#VALUE!")]
    [TestCase("RATE&\"x\"", "#VALUE!")]
    [TestCase("RATE=RATE", "#VALUE!")]
    [TestCase("MAX(RATE,1)", "#VALUE!")]
    [TestCase("AND(RATE)", "#VALUE!")]
    [TestCase("ABS(RATE)", "#VALUE!")]
    [TestCase("N(RATE)", "#VALUE!")]
    [TestCase("T(RATE)", "#VALUE!")]
    [TestCase("LEN(RATE)", "#VALUE!")]
    [TestCase("SUM(LAMBDA(x,x))", "#VALUE!")]
    [TestCase("LAMBDA(x,x)+1", "#VALUE!")]
    [TestCase("IF(TRUE,RATE)", "#CALC!")]
    [TestCase("IFNA(RATE,1)", "#CALC!")]
    [TestCase("CHOOSE(1,RATE)", "#CALC!")]
    [TestCase("INDEX(RATE,1)", "#CALC!")]
    [TestCase("ISERR(RATE)", "FALSE")]
    [TestCase("ISNA(RATE)", "FALSE")]
    [TestCase("ISNUMBER(RATE)", "FALSE")]
    [TestCase("ISTEXT(RATE)", "FALSE")]
    [TestCase("ISLOGICAL(RATE)", "FALSE")]
    [TestCase("ISREF(RATE)", "FALSE")]
    [TestCase("TYPE(RATE)", "128")]
    [TestCase("TYPE(LAMBDA(x,x))", "128")]
    [TestCase("COUNT(RATE)", "0")]
    [TestCase("COUNTA(RATE)", "1")]
    [TestCase("ROWS(RATE)", "1")]
    [TestCase("COLUMNS(RATE)", "1")]
    [TestCase("ISBLANK(RATE)", "FALSE")]
    [TestCase("ISNONTEXT(RATE)", "TRUE")]
    [TestCase("ISEVEN(RATE)", "#VALUE!")]
    [TestCase("SUM(A1:A2,RATE)", "#VALUE!")]
    [TestCase("AVERAGE(RATE)", "#VALUE!")]
    [TestCase("CONCAT(RATE)", "#VALUE!")]
    [TestCase("TEXTJOIN(\",\",,RATE)", "#VALUE!")]
    [TestCase("ROUND(RATE,0)", "#VALUE!")]
    [TestCase("NOT(RATE)", "#VALUE!")]
    [TestCase("IFERROR(RATE*2,-1)", "-1")]
    [TestCase("ISERROR(RATE*2)", "TRUE")]
    [TestCase("ERROR.TYPE(RATE*2)", "3")]
    [TestCase("COUNTA(RATE,1)", "2")]
    [Issue("338")]
    public void Function_as_a_value_has_the_result_of_Excel(string formula, string expected)
    {
        using var stream = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet();
            ws.Cell("A1").Value = 1;
            ws.Cell("A2").Value = 2;
            ws.Cell("Z1").SetDynamicFormulaA1(formula);
            Assert.AreEqual(expected, ws.Cell("Z1").Value.ToString(CultureInfo.InvariantCulture));
            Assert.AreEqual(expected, ws.Evaluate(formula).ToString(CultureInfo.InvariantCulture));
            wb.SaveAs(stream);
        }

        stream.Position = 0;
        using (var wb = new XLWorkbook(stream))
        {
            var cell = wb.Worksheet(1).Cell("Z1");
            StringAssert.Contains("_xleta.RATE", cell.FormulaA1.Replace("LAMBDA(_xlpm.x,_xlpm.x)", "_xleta.RATE"));
            wb.RecalculateAllFormulas();
            Assert.AreEqual(expected, cell.Value.ToString(CultureInfo.InvariantCulture));
        }
    }

    // The first two texts are recorded in Excel. The others follow from the rule for them.
    [TestCase("SUM", "_xleta.SUM")]
    [TestCase("ISREF(SUM)", "ISREF(_xleta.SUM)")]
    [TestCase("1+isnumber( (average) )", "1+isnumber( (_xleta.average) )")]
    [TestCase("Year!$T$1+SUM(Year!N:N,'Year'!A1)", "Year!$T$1+SUM(Year!N:N,'Year'!A1)")]
    [TestCase("ISERROR(Total)", "ISERROR(Total)")]
    [TestCase("\"SUM\"&LEN(\"a\")", "\"SUM\"&LEN(\"a\")")]
    [TestCase("LET(max,1,max+1)", "_xlfn.LET(_xlpm.max,1,_xlpm.max+1)")]
    [TestCase("SUM(1,2)+Year!Days", "SUM(1,2)+Year!Days")]
    [Issue("338")]
    public void Save_adds_the_prefix_of_a_function(string formula, string expected)
    {
        using var stream = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = CreateSheet(wb);
            wb.AddWorksheet("Year");
            ws.Cell("M1").FormulaA1 = formula;
            ws.Range("N1:N2").FormulaArrayA1 = formula;
            wb.DefinedNames.Add("Test", formula);
            wb.SaveAs(stream);
        }

        stream.Position = 0;
        using (var wb = new XLWorkbook(stream))
        {
            Assert.AreEqual(expected, wb.Worksheet(1).Cell("M1").FormulaA1);
            Assert.AreEqual(expected, wb.Worksheet(1).Cell("N1").FormulaA1);
            Assert.AreEqual(expected, wb.DefinedNames.DefinedName("Test").RefersTo);
        }
    }

    // The results are not recorded, but they follow from the meaning of the functions.
    [TestCase("LET(g,LAMBDA(f,f(4)),g(SQRT))", "2")]
    [TestCase("LET(k,9,LAMBDA(f,f(k)))(SQRT)", "3")]
    [TestCase("LAMBDA(x,SUM)(1)(2,3)", "5")]
    [TestCase("LET(g,LAMBDA(x,SUM),g(1)(2,3))", "5")]
    [TestCase("LET(g,LAMBDA(f,f(4)),h,SQRT,k,g,k(h))", "2")]
    [TestCase("LAMBDA(x,LAMBDA(f,f(x)))(4)(SQRT)", "2")]
    [TestCase("LET(a,LAMBDA(h,h(SQRT)),a(LAMBDA(f,f(4))))", "2")]
    [TestCase("SWITCH(2,1,MAX,2,SUM,MIN)(2,3)", "5")]
    [TestCase("IFS(A1>9,MAX,TRUE,SUM)(2,3)", "5")]
    [TestCase("LET(f,SUM,TYPE(f))", "128")]
    [TestCase("LET(sum,1,TYPE(sum))", "1")]
    [TestCase("TYPE(LET)", "16")]
    [TestCase("SUM(GROUPBY(A1:A2,A1:A2,CHOOSE(1,SUM),0,0))", "6")]
    [Issue("338")]
    public void Function_can_be_an_argument_or_a_result(string formula, string expected)
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);
        ws.Cell("M1").SetDynamicFormulaA1(formula);
        Assert.AreEqual(expected, ws.Cell("M1").Value.ToString(CultureInfo.InvariantCulture));
        Assert.AreEqual(expected, ws.Evaluate(formula).ToString(CultureInfo.InvariantCulture));
    }

    [Test]
    [Issue("338")]
    public void Formula_without_a_sheet_can_have_a_function_as_a_value()
    {
        using var wb = new XLWorkbook();
        Assert.AreEqual(128, wb.Evaluate("TYPE(SUM)"));
        Assert.AreEqual(128, XLWorkbook.EvaluateExpr("TYPE(SUM)"));
    }

    // A check workbook has the result of Excel for a defined name in TYPE. The priority of a table is not recorded.
    [Test]
    [Issue("338")]
    public void Defined_name_or_table_has_priority_also_if_it_comes_after_the_formula()
    {
        using var stream = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = CreateSheet(wb);
            ws.Cell("M1").FormulaA1 = "A1*Rate";
            ws.Cell("M2").FormulaA1 = "TYPE(Days)";
            ws.Cell("M3").FormulaA1 = "ISREF(Year)";
            Assert.AreEqual(XLError.IncompatibleValue, ws.Cell("M1").Value);
            Assert.AreEqual(128, ws.Cell("M2").Value);

            wb.DefinedNames.Add("Test", "ISNUMBER(Rate)");
            wb.DefinedNames.Add("Rate", "5");
            ws.DefinedNames.Add("Days", "\"text\"");
            ws.Cell("G1").InsertTable(new[] { 7 }, "Year");
            AssertNames(ws);
            AssertNames(ws.CopyTo("Copy"));
            wb.SaveAs(stream);
        }

        stream.Position = 0;
        using (var wb = new XLWorkbook(stream))
        {
            AssertNames(wb.Worksheet(1));
            AssertNames(wb.Worksheet("Copy"));
            Assert.AreEqual("ISREF(Year)", wb.Worksheet(1).Cell("M3").FormulaA1);
            Assert.AreEqual("ISNUMBER(Rate)", wb.DefinedNames.DefinedName("Test").RefersTo);

            // Without the name, the formula has the function again.
            wb.DefinedNames.Delete("Rate");
            Assert.AreEqual(XLError.IncompatibleValue, wb.Worksheet(1).Cell("M1").Value);
        }

        static void AssertNames(IXLWorksheet ws)
        {
            Assert.AreEqual("A1*Rate", ws.Cell("M1").FormulaA1);
            Assert.AreEqual(ws.Cell("A1").Value.GetNumber() * 5, ws.Cell("M1").Value);
            Assert.AreEqual("TYPE(Days)", ws.Cell("M2").FormulaA1);
            Assert.AreEqual(2, ws.Cell("M2").Value);
            Assert.AreEqual(true, ws.Evaluate("Test"));
        }
    }

    // A check workbook has the result of Excel for SUM(MAP({4},Even)) and the name LAMBDA(x,x+100). The other results are not recorded.
    [TestCase("SUM(MAP({4},Even))", "104", "4")]
    [TestCase("GROUPBY(A1:A1,A1:A1,Even,0,0)", "1|101", "1|#VALUE!")]
    [TestCase("GROUPBY(A1:A1,A1:A1,HSTACK(Even,SUM),0,0)", "|CUSTOM|SUM;1|101|1", "|EVEN|SUM;1|#VALUE!|1")]
    [TestCase("LET(f,Even,f(3))", "103", "4")]
    [TestCase("CHOOSE(1,Even,SUM)(5)", "105", "6")]
    [TestCase("LAMBDA(f,f(6))(Even)", "106", "6")]
    [Issue("338")]
    public void Defined_name_has_priority_over_a_function_that_the_formula_calls(string formula, string expected, string functionResult)
    {
        using var stream = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = CreateSheet(wb);
            ws.Cell("K20").SetDynamicFormulaA1(formula);
            ws.RecalculateAllFormulas();
            Assert.AreEqual(functionResult, SpilledText.Get(ws, "K20"));

            wb.DefinedNames.Add("Even", "LAMBDA(x,SUM(x)+100)");
            ws.RecalculateAllFormulas();
            Assert.AreEqual(expected, SpilledText.Get(ws, "K20"));
            wb.SaveAs(stream);
        }

        stream.Position = 0;
        using (var wb = new XLWorkbook(stream))
        {
            StringAssert.DoesNotContain("_xleta.Even", wb.Worksheet(1).Cell("K20").FormulaA1);
            wb.RecalculateAllFormulas();
            Assert.AreEqual(expected, SpilledText.Get(wb.Worksheet(1), "K20"));
        }
    }

    [Test]
    [Issue("338")]
    public void Defined_name_has_priority_over_a_function_in_a_lambda_for_blank_cells()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        wb.DefinedNames.Add("Even", "LAMBDA(x,ROW(x))");
        ws.Cell("C1").FormulaA1 = "SUM(MAP(A1:A100,LAMBDA(x,SUM(BYROW(x,Even)))))";
        Assert.AreEqual(5050, ws.Cell("C1").Value);
    }

    // The result of Excel for a table is not recorded.
    [Test]
    [Issue("338")]
    public void Table_has_priority_over_a_function_that_the_formula_calls()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);
        ws.Cell("M1").FormulaA1 = "SUM(BYROW(A1:A2,PRODUCT))";
        var result = ws.Cell("M1").Value;
        Assert.IsTrue(result.IsNumber);

        // A formula before the table has no brackets, so the name is an error and not a function.
        ws.Cell("G1").InsertTable(new[] { 7 }, "Product");
        Assert.AreEqual(XLError.IncompatibleValue, ws.Cell("M1").Value);

        ws.Cell("M2").FormulaA1 = "SUM(BYROW(A1:A2,PRODUCT))";
        Assert.AreEqual("SUM(_xlfn.BYROW(A1:A2,PRODUCT[]))", ws.Cell("M2").FormulaA1);
        Assert.AreEqual(XLError.IncompatibleValue, ws.Cell("M2").Value);

        ws.Tables.Remove("Product");
        Assert.AreEqual(result, ws.Cell("M1").Value);
    }

    [Test]
    [Issue("338")]
    public void Table_with_the_text_of_a_function_changes_the_result()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);
        ws.Cell("M1").FormulaA1 = "TYPE(Year)";
        Assert.AreEqual(128, ws.Cell("M1").Value);

        // The formula has no brackets for the table, so the name is #NAME?.
        var table = ws.Cell("G1").InsertTable(new[] { 7 }, "Year");
        Assert.AreEqual(16, ws.Cell("M1").Value);
        table.Name = "Other";
        Assert.AreEqual(128, ws.Cell("M1").Value);
        table.Name = "Year";
        Assert.AreEqual(16, ws.Cell("M1").Value);
        ws.Tables.Remove("Year");
        Assert.AreEqual(128, ws.Cell("M1").Value);
    }

    [Test]
    [Issue("338")]
    public void Save_keeps_a_name_of_a_sheet_in_a_defined_name_of_the_workbook()
    {
        using var stream = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = CreateSheet(wb);
            ws.DefinedNames.Add("Rate", "5");
            wb.DefinedNames.Add("Test", "ISNUMBER(Rate)");
            Assert.AreEqual(true, ws.Evaluate("Test"));
            wb.SaveAs(stream);
        }

        stream.Position = 0;
        using (var wb = new XLWorkbook(stream))
        {
            Assert.AreEqual("ISNUMBER(Rate)", wb.DefinedNames.DefinedName("Test").RefersTo);
            Assert.AreEqual(true, wb.Worksheet(1).Evaluate("Test"));
        }
    }

    // FORMULATEXT writes a function in upper case and a name as it is. Excel stores the function in upper case.
    [TestCase("TYPE(sum)", "=TYPE(SUM)")]
    [TestCase("TYPE(_xleta.sum)", "=TYPE(SUM)")]
    [TestCase("TYPE(rate)", "=TYPE(rate)")]
    [TestCase("LET(max,1,max)", "=LET(max,1,max)")]
    [Issue("338")]
    public void Text_of_a_formula_has_the_function_in_upper_case(string formula, string expected)
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);
        wb.DefinedNames.Add("Rate", "5");
        ws.Cell("M1").FormulaA1 = formula;
        Assert.AreEqual(expected, ws.Evaluate("FORMULATEXT(M1)"));
    }

    // A different program can write the local names without their prefix.
    [TestCase("_xlfn.LET(max,1,max+1)", "_xlfn.LET(max,1,max+1)")]
    [TestCase("_xlfn.LET(max,max,TYPE(max))", "_xlfn.LET(max,_xleta.max,TYPE(max))")]
    [TestCase("_xlfn.LET(_xlpm.max,1,max+1)", "_xlfn.LET(_xlpm.max,1,max+1)")]
    [TestCase("_xlfn.LAMBDA(_xlop.max,max+TYPE(min))(1)+TYPE(max)", "_xlfn.LAMBDA(_xlop.max,max+TYPE(_xleta.min))(1)+TYPE(_xleta.max)")]
    [TestCase("=_xlfn.LET(1,sum,max,2,max+TYPE(sum))", "=_xlfn.LET(1,_xleta.sum,max,2,max+TYPE(_xleta.sum))")]
    [TestCase("TYPE(SUM", "TYPE(SUM")]
    [Issue("338")]
    public void Text_of_a_file_keeps_local_names_without_a_prefix(string formula, string expected)
    {
        using var wb = new XLWorkbook();
        var ws = (XLWorksheet)wb.AddWorksheet();
        Assert.AreEqual(expected, FormulaTransformation.GetFileText(formula, (XLWorkbook)wb, ws));
    }

    [Test]
    [Issue("338")]
    public void Function_as_an_argument_can_read_each_cell()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);
        ws.Cell("M1").FormulaA1 = "LET(g,LAMBDA(f,f(\"A1\")*2),g(INDIRECT))";
        ws.Cell("A1").Value = 5;
        Assert.AreEqual(10, ws.Cell("M1").Value);
        ws.Cell("A1").Value = 7;
        Assert.AreEqual(14, ws.Cell("M1").Value);
    }

    [TestCase("MAP(A1:A2,LAMBDA(x,x))", "_xlfn.MAP(A1:A2,_xlfn.LAMBDA(_xlpm.x,_xlpm.x))")]
    [TestCase("MAP(A1:A2,SUM)", "_xlfn.MAP(A1:A2,_xleta.SUM)")]
    [TestCase("BYROW(A1:A2,COUNTA)", "_xlfn.BYROW(A1:A2,_xleta.COUNTA)")]
    [TestCase("BYCOL(A1:A2,SUM)", "_xlfn.BYCOL(A1:A2,_xleta.SUM)")]
    [TestCase("REDUCE(0,A1:A2,SUM)", "_xlfn.REDUCE(0,A1:A2,_xleta.SUM)")]
    [TestCase("SCAN(0,A1:A2,SUM)", "_xlfn.SCAN(0,A1:A2,_xleta.SUM)")]
    [TestCase("MAKEARRAY(1,2,SUM)", "_xlfn.MAKEARRAY(1,2,_xleta.SUM)")]
    [TestCase("LAMBDA(x,[y],ISOMITTED(y))(1)", "_xlfn.LAMBDA(_xlpm.x,_xlop.y,_xlfn.ISOMITTED(_xlpm.y))(1)")]
    [TestCase("LAMBDA(f,x,f(x))(ABS,A1)", "_xlfn.LAMBDA(_xlpm.f,_xlpm.x,_xlpm.f(_xlpm.x))(_xleta.ABS,A1)")]
    [TestCase("LET(f,ABS,f(-2))", "_xlfn.LET(_xlpm.f,_xleta.ABS,_xlpm.f(-2))")]
    [TestCase("LET(f,SUM,g,f,BYROW(A1:A2,g))", "_xlfn.LET(_xlpm.f,_xleta.SUM,_xlpm.g,_xlpm.f,_xlfn.BYROW(A1:A2,_xlpm.g))")]
    [TestCase("LET(f,IF(A1=1,SUM,MAX),f(4,5))", "_xlfn.LET(_xlpm.f,IF(A1=1,_xleta.SUM,_xleta.MAX),_xlpm.f(4,5))")]
    [TestCase("CHOOSE(2,SUM,ABS)(-5)", "CHOOSE(2,_xleta.SUM,_xleta.ABS)(-5)")]
    [TestCase("LET(f,LET(g,MAX,g),f(1,2))", "_xlfn.LET(_xlpm.f,_xlfn.LET(_xlpm.g,_xleta.MAX,_xlpm.g),_xlpm.f(1,2))")]
    public void Set_of_formula_adds_prefixes_that_load(string formula, string expected)
    {
        using var stream = new MemoryStream();
        string normal, dynamic;
        using (var wb = new XLWorkbook())
        {
            var ws = CreateSheet(wb);
            ws.Cell("M1").FormulaA1 = formula;
            ws.Cell("P1").SetDynamicFormulaA1(formula);

            // Only the save adds the prefix of a function.
            Assert.AreEqual(expected.Replace("_xleta.", ""), ws.Cell("M1").FormulaA1);
            Assert.AreEqual(expected.Replace("_xleta.", ""), ws.Cell("P1").FormulaA1);
            normal = ws.Cell("M1").Value.ToString(CultureInfo.InvariantCulture);
            dynamic = SpilledText.Get(ws, "P1");
            wb.SaveAs(stream);
        }

        stream.Position = 0;
        using (var wb = new XLWorkbook(stream))
        {
            var ws = wb.Worksheet(1);
            Assert.AreEqual(expected, ws.Cell("M1").FormulaA1);
            Assert.AreEqual(expected, ws.Cell("P1").FormulaA1);
            wb.RecalculateAllFormulas();
            Assert.AreEqual(normal, ws.Cell("M1").Value.ToString(CultureInfo.InvariantCulture));
            Assert.AreEqual(dynamic, SpilledText.Get(ws, "P1"));
        }
    }

    private static string Calculate(string formula)
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);
        ws.Cell("K20").SetDynamicFormulaA1(formula);
        ws.RecalculateAllFormulas();
        return SpilledText.Get(ws, "K20");
    }

    private static IXLWorksheet CreateSheet(XLWorkbook wb)
    {
        var ws = wb.AddWorksheet("Sheet1");
        ws.Cell("A1").InsertData(new[] { 1, 2, 3, 4 });
        ws.Cell("E1").InsertData(new[] { new[] { 1, 2, 3 }, new[] { 4, 5, 6 } });
        ws.Cell("H1").InsertData(new[] { new[] { true, true }, new[] { true, false }, new[] { false, false } });
        wb.DefinedNames.Add("Double", "LAMBDA(x,x*2)");
        wb.DefinedNames.Add("GetRow", "LAMBDA(x,ROW(x))");
        return ws;
    }
}
