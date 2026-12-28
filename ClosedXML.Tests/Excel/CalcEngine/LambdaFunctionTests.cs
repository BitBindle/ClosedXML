using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Threading;
using ClosedXML.Excel;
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
        Assert.That(ws.Cell("A1").FormulaA1, Does.Contain("_xleta.ABS"));
    }

    [TestCase("SUM(MAP(A:A,LAMBDA(x,x*2)))", 20)]
    [TestCase("SUM(MAP(A:A,LAMBDA(x,x+1)))", 1048586)]
    [TestCase("SUM(MAP(A:B,LAMBDA(x,IF(ISBLANK(x),1,0))))", 2097148)]
    [TestCase("COUNT(MAP(A:B,A:A,LAMBDA(x,y,x+y+1)))", 1048576)]
    [TestCase("REDUCE(0,A:A,LAMBDA(a,b,a+b))", 10)]
    [TestCase("MAX(SCAN(0,A:A,LAMBDA(a,b,a+b)))", 10)]
    [TestCase("SUM(BYROW(A:G,LAMBDA(r,SUM(r))))", 31)]
    [TestCase("SUM(BYROW(A:G,SUM))", 31)]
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
            Assert.AreEqual(expected, ws.Cell("M1").FormulaA1);
            Assert.AreEqual(expected, ws.Cell("P1").FormulaA1);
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
