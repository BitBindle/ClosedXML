using System.Globalization;
using System.Linq;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

/// <summary>
/// <c>OFFSET</c> and <c>INDIRECT</c> with an array in an argument of one value. The tests with the results of Excel use recorded
/// results of the repository DnaCalc/DnaCalc. The other tests follow the rules of these results.
/// </summary>
[TestFixture]
[SetCulture("en-US")]
[Issue("385")]
public class ReferencesArrayTests
{
    [TestCase("SUMPRODUCT(SUBTOTAL(9,OFFSET(A1,{0;1},0,2)))", "8")]
    [TestCase("SUM(SUBTOTAL(9,OFFSET(A1,{0;1},0,2)))", "8")]
    [TestCase("SUM(N(OFFSET(A1,{0;1;2},0)))", "6")]
    [TestCase("SUM(SUMIF(OFFSET(A1,{0;1},0,2),\">1\"))", "7")]
    [TestCase("SUMPRODUCT(COUNTIF(OFFSET(A1,{0,1},0,2),\">1\"))", "3")]
    [TestCase("SUMPRODUCT(AREAS(OFFSET(A1,{0;1},0)))", "2")]
    [TestCase("SUMPRODUCT(SUBTOTAL(9,INDIRECT({\"A1:A2\";\"B1:B2\"})))", "33")] // Recorded with different cells
    [TestCase("SUM(OFFSET(A1,{0,1,2},0))", "1")]
    [TestCase("SUM(OFFSET(A1,{0;1},0,2))", "3")]
    [TestCase("ROWS(OFFSET(A1,{0;1;2},0))", "1")]
    [TestCase("ISREF(OFFSET(A1,{0;1},0))", "TRUE")]
    [TestCase("SUMPRODUCT(ROW(OFFSET(A1,{0;1},0)))", "1")]
    [TestCase("T.TEST({1;2;4},OFFSET(A1,{0;1;2},0),2,1)", "#DIV/0!")] // Recorded with different cells, as the next formulas
    [TestCase("T.TEST(OFFSET(A1,{0;1;2},0),{1;2;4},2,1)", "#NUM!")]
    [TestCase("T.TEST({1;2;4},OFFSET(A1,{0;1;2},0),2,2)", "#NUM!")]
    [TestCase("F.TEST({1;2;4},OFFSET(A1,{0;1;2},0))", "#NUM!")]
    [TestCase("CORREL({1;2;4},OFFSET(A1,{0;1;2},0))", "#DIV/0!")]
    [TestCase("ROWS(UNIQUE(OFFSET(Data!A1,{0;0},0)))", "2")]
    [TestCase("ROWS(UNIQUE(INDIRECT({\"Data!A1\";\"Data!A1\"})))", "2")]
    [TestCase("ROUND(T.TEST({1;2;4},{1;3;4},OFFSET(A2,{0;1},0),1),6)", "0.42265")] // Not recorded. The third argument has one value.
    public void Normal_formula_has_the_result_of_excel(string formula, string expected)
    {
        using var wb = CreateWorkbook();
        var cell = wb.Worksheet(1).Cell("F1");
        cell.FormulaA1 = formula;
        Assert.AreEqual(expected, cell.Value.ToString(CultureInfo.InvariantCulture));
    }

    [TestCase("SUMPRODUCT(SUMIFS(OFFSET(B1,{0;1},0,2),OFFSET(A1,{0;1},0,2),\">1\"))", "70")]
    [TestCase("SUMPRODUCT(SUBTOTAL(3,OFFSET(A1,ROW(A1:A3)-ROW(A1),0))*(A1:A3>1))", "2")]
    [TestCase("OFFSET(A2,{0;1},0)", "2")]
    [TestCase("@OFFSET(A2,{0;1},0)", "2")]
    [TestCase("-OFFSET(A2,{0;1},0)", "-2")]
    [TestCase("SUMPRODUCT(OFFSET(A1,{0;1},0,2)*1)", "3")]
    [TestCase("SUMPRODUCT(+OFFSET(A1,{0;1},0,2))", "3")]
    [TestCase("SUM(A1:OFFSET(A1,{1;2},0))", "3")]
    [TestCase("SUM(INDEX(OFFSET(A1,{0;1},0,2),2))", "2")]
    [TestCase("SUM(OFFSET(D1,{0;1},0)#)", "6")]
    [TestCase("SUM(ANCHORARRAY(OFFSET(D1,{0;1},0)))", "6")]
    [TestCase("LAMBDA(x,IF(OFFSET(A1,{0},0),5,6))(1)", "5")]
    [TestCase("LAMBDA(x,IF(OFFSET(A1,{0;1},0),5,1/0))(1)", "5")]
    [TestCase("LAMBDA(x,IF(INDIRECT({\"A1\"}),5,6))(1)", "5")]
    [TestCase("LAMBDA(x,IF(INDIRECT({\"Z9\",\"A1\"}),5,6))(1)", "6")]
    [TestCase("SUM(MAP(A1:A3,LAMBDA(x,OFFSET(x,{0},1))))", "60")]
    [TestCase("SUM(MAP(A1:A3,LAMBDA(x,OFFSET(x,{0;1},1))))", "60")]
    [TestCase("SUM(SCAN(0,A1:A3,LAMBDA(a,x,OFFSET(x,{0},1))))", "60")]
    [TestCase("REDUCE(0,A1:A3,LAMBDA(a,x,OFFSET(x,{0},1)))", "30")]
    [TestCase("SUM(GROUPBY({1;2},{5;6},LAMBDA(v,OFFSET(A1,{0},1)),0,0))", "23")]
    public void Normal_formula_uses_first_reference_or_each_reference(string formula, string expected)
    {
        using var wb = CreateWorkbook();
        wb.Worksheet(1).Cell("D1").SetDynamicFormulaA1("SEQUENCE(3)");
        var cell = wb.Worksheet(1).Cell("F1");
        cell.FormulaA1 = formula;
        Assert.AreEqual(expected, cell.Value.ToString(CultureInfo.InvariantCulture));
    }

    [TestCase("MROUND(OFFSET($A$1,{0;1},0,2),2)")]
    [TestCase("EDATE(1,OFFSET($A$1,{0;1},0,2))")]
    [TestCase("SUMPRODUCT(MROUND(OFFSET($A$1,{0;1},0,3),2))")]
    [TestCase("DSUM($A$1:$B$6,OFFSET($A$1,{0;1},0,2),$H$1:$H$2)")]
    [TestCase("SUMPRODUCT(DSUM($A$1:$B$6,OFFSET($A$1,{0;1},0,2),$H$1:$H$2))")]
    [TestCase("N(INDIRECT({\"Sheets\"}))")]
    [TestCase("SUBTOTAL(9,INDIRECT({\"Sheets\"}))")]
    [TestCase("MATCH(1,INDIRECT({\"Sheets\"}),0)")]
    public void Function_refuses_first_reference_as_it_refuses_a_range(string formula)
    {
        using var wb = CreateWorkbook();
        wb.Worksheet(1).CopyTo("Second");
        wb.DefinedNames.Add("Sheets", "Data:Second!$A$1");
        var cell = wb.Worksheet(1).Cell("F1");
        cell.FormulaA1 = formula;
        Assert.AreEqual(XLError.IncompatibleValue, cell.Value);
    }

    [TestCase("SUM(OFFSET(A1,{0,1,2},0))", "6")]
    [TestCase("SUM(OFFSET(A1,{0;1;2},0,2))", "6")]
    [TestCase("SUBTOTAL(9,OFFSET(A1,{0;1;2},0,2))", "3;5;7")]
    [TestCase("SUM(SUBTOTAL(9,OFFSET(A1,{0;1;2},0,2)))", "15")]
    [TestCase("N(OFFSET(A1,{0;1;2},0))", "1;2;3")]
    [TestCase("SUMIF(OFFSET(A1,{0;1},0,3),\">2\")", "3;7")]
    [TestCase("SUM(INDIRECT({\"A1\",\"A2\",\"B1\"}))", "13")]
    [TestCase("ROWS(OFFSET(A1,{0;1;2},0))", "3")]
    [TestCase("OFFSET(A1,{0;1;2},0)", "#VALUE!;#VALUE!;#VALUE!")]
    [TestCase("COUNT(OFFSET(A1,{0,1,2},0))", "0")]
    [TestCase("COUNTA(OFFSET(A1,{0,1,2},0))", "3")]
    [TestCase("MAX(OFFSET(A1,{0,1,2},0,2))", "3")]
    [TestCase("AVERAGE(OFFSET(A1,{0,1,2},0))", "2")]
    [TestCase("ISREF(OFFSET(A1,{0;1},0))", "FALSE")]
    [TestCase("AREAS(OFFSET(A1,{0;1},0))", "1;1")]
    [TestCase("ROW(OFFSET(A1,{0;1},0))", "1;2")]
    [TestCase("SUM(OFFSET(A1,{0,1,2},0)*1)", "#VALUE!")]
    [TestCase("TEXT(OFFSET(A1,{0;1},0),\"0.0\")", "#VALUE!;#VALUE!")]
    [TestCase("INDEX(OFFSET(A1,{0;1},0,2),1,1)", "1;2")]
    [TestCase("T(OFFSET(C1,{0;1},0))", "x;")]
    [TestCase("SUM(INDIRECT({\"A1:A2\",\"B1:B2\"}))", "11")]
    [TestCase("MIN(OFFSET(A1,{0;1;2},0,2))", "1")]
    [TestCase("STDEV(OFFSET(A1,{0;1;2},0,2))", "1")]
    [TestCase("ROUND(NPV(0.1,OFFSET(A1,{0;1;2},0,2)),9)", "4.815927874")]
    [TestCase("SUMPRODUCT(OFFSET(A1,{0;1;2},0,2))", "0")]
    [TestCase("FORECAST.ETS(5,OFFSET(A1,{0;1;2;3},0),{1;2;3;4})", "#DIV/0!")]
    [TestCase("FORECAST.ETS.STAT(OFFSET(A1,{0;1;2;3},0),{1;2;3;4},1)", "#DIV/0!")]
    [TestCase("MEDIAN(OFFSET(A1,{0;1;2},0,2))", "#VALUE!")]
    [TestCase("MATCH(2,OFFSET(A1,{0;1;2},0,2),0)", "#N/A")]
    [TestCase("CORREL(OFFSET(A1,{0;1;2},0,2),OFFSET(A1,{0;1;2},0,2))", "#NUM!")]
    [TestCase("CORREL(OFFSET(A1,{0;1;2},0),{1;2;4})", "#NUM!")]
    [TestCase("CORREL({1;2;4},OFFSET(A1,{0;1;2},0))", "#DIV/0!")]
    [TestCase("T.TEST({1;2;4},OFFSET(A1,{0;1;2},0),2,1)", "#DIV/0!")]
    [TestCase("T.TEST({1;2;4},OFFSET(A1,{0;1;2},0),2,2)", "#NUM!")]
    [TestCase("T.TEST(OFFSET(A1,{0;1;2},0),{1;2;4},2,1)", "#NUM!")]
    [TestCase("FORECAST(2,{1;#N/A;4},OFFSET(A1,{0;1;2},0))", "#N/A")]
    [TestCase("FORECAST(2,OFFSET(A1,{0;1;2},0),{1;#N/A;4})", "#NUM!")]
    [TestCase("AND(OFFSET(A1,{0;1;2},0,2))", "#N/A")]
    [TestCase("ISERROR(OFFSET(A1,{0;1;2},0,2))", "TRUE;TRUE;TRUE")]
    [TestCase("IFERROR(OFFSET(A1,{0;1;2},0,2),0)", "0;0;0")]
    [TestCase("RANK(1,OFFSET(A1,{0;1;2},0,2))", "2;#N/A;#N/A")]
    [TestCase("COUNTIFS(OFFSET(A1,{0;1;2},0,2),\">1\")", "1;2;2")]
    [TestCase("INDEX(OFFSET(A1,{0;1;2},0,2),2,1)", "2;3")]
    [TestCase("REDUCE(0,OFFSET(A1,{0;1;2},0,2),LAMBDA(a,v,a+v))", "6;9")]
    [TestCase("T(OFFSET(A1,{0;1;2},0,2))", ";;")]
    [TestCase("AGGREGATE(9,0,A1:A2,OFFSET(A1,{0;1;2},0,2))", "6;8;10")]
    [TestCase("AGGREGATE(9,0,OFFSET(A1,{0;1;2},0,2))", "#VALUE!")]
    [TestCase("ROW(OFFSET(OFFSET(A1,{0;1},0),1,0))", "2;3")]
    [TestCase("SUM(VSTACK(OFFSET(A1,{0;1},0),1000))", "1003")] // Recorded with different cells
    [TestCase("SUM(XLOOKUP(2,{1;2},OFFSET(B1,{0;1},0)))", "20")] // Recorded with different cells
    public void Dynamic_array_formula_has_the_result_of_excel(string formula, string expected)
    {
        using var wb = CreateWorkbook();
        Assert.AreEqual(expected, CalculateDynamic(wb, formula));
    }

    [TestCase("LOOKUP(2,{1;2},OFFSET(B1,{0;1},0))", "20")]
    [TestCase("OFFSET(A1,{0;-1},0)", "#VALUE!;#REF!")]
    [TestCase("SUBTOTAL(9,OFFSET(A1,{0;-1},0))", "1;#REF!")]
    [TestCase("SUBTOTAL(9,OFFSET(A1,{-1;-2},0))", "#REF!;#REF!")]
    [TestCase("SUM(SUMIF(INDIRECT({\"Missing!A1\",\"Missing!B1\"}),1))", "#REF!")]
    [TestCase("COUNTIF(OFFSET(A1,{0;1},0,2),{\">1\",\">2\"})", "1,0;2,1")]
    [TestCase("COUNTIF(OFFSET(A1,{0;1},0,2),{1;2;3})", "1;1;#N/A")]
    [TestCase("SUM(+OFFSET(A1,{0;1;2},0,2))", "#VALUE!")]
    [TestCase("SUBTOTAL(9,+OFFSET(A1,{0;1;2},0,2))", "#VALUE!")]
    public void Dynamic_array_formula_has_a_result_for_each_reference(string formula, string expected)
    {
        using var wb = CreateWorkbook();
        Assert.AreEqual(expected, CalculateDynamic(wb, formula));
    }

    // Some cells are different from the cells of the recorded results.
    [TestCase("SUM(VSTACK(OFFSET(K1,{0;1},0),1000))", "1011")]
    [TestCase("SUMPRODUCT(VSTACK(OFFSET(K1,{0;1},0),1000),{1;1;1})", "1000")]
    [TestCase("SUMPRODUCT(OFFSET(K1,{0;1},0),{1;1})", "0")]
    [TestCase("N(TAKE(OFFSET(K1,{0;1},0),2))", "1;10")]
    [TestCase("ROW(TAKE(OFFSET(K1,{0;1},0),2))", "1;2")]
    [TestCase("SUM(XLOOKUP(2,{1;2},OFFSET(K1,{0;1},0)))", "10")]
    [TestCase("VLOOKUP(10,HSTACK(OFFSET(K1,{0;1},0),{5;6}),2,FALSE)", "#N/A")]
    [TestCase("VLOOKUP(10,HSTACK(OFFSET(K1,{0;1},0),{5;6}),2,TRUE)", "#N/A")]
    [TestCase("HLOOKUP(10,VSTACK(OFFSET(K1,{0,1},0),{5,6}),2,FALSE)", "#N/A")]
    [TestCase("LOOKUP(10,OFFSET(K1,{0;1},0),{5;6})", "#N/A")]
    [TestCase("VLOOKUP(2,HSTACK({1;2},OFFSET(K1,{0;1},0)),2,TRUE)", "10")]
    [TestCase("VLOOKUP(2,HSTACK({1;2},OFFSET(K1,{0;1},0,1,2)),2,FALSE)", "10,10000")]
    [TestCase("TYPE(VLOOKUP(2,HSTACK({1;2},OFFSET(K1,{0;1},0)),2,FALSE))", "1")]
    [TestCase("ISREF(VLOOKUP(2,HSTACK({1;2},OFFSET(K1,{0;1},0)),2,FALSE))", "FALSE")]
    [TestCase("ISBLANK(VLOOKUP(2,HSTACK({1;2},OFFSET(K7,{0;1},0)),2,FALSE))", "TRUE")]
    [TestCase("LOOKUP(9,{1;5},OFFSET(K1,{0;1},0,1,2))", "10,10000")]
    [TestCase("ISREF(XLOOKUP(2,{1;2},OFFSET(K1,{0;1},0,1,2)))", "TRUE")]
    [TestCase("ISREF(INDEX(HSTACK({1;2},OFFSET(K1,{0;1},0)),2,2))", "TRUE")]
    [TestCase("ISREF(INDEX(OFFSET(A1,{0;1;2},0,2),1,1))", "TRUE")]
    [TestCase("INDEX(OFFSET(A1,{0;1;2},0),2)", "#VALUE!")]
    [TestCase("AGGREGATE(14,6,OFFSET(K1,{0;1},0),1)", "#VALUE!")]
    [TestCase("AGGREGATE(16,6,OFFSET(K1,{0;1},0),0.5)", "#VALUE!")]
    [TestCase("AGGREGATE(14,6,VSTACK(OFFSET(K1,{0;1},0),1000),1)", "#VALUE!")]
    [TestCase("AGGREGATE(14,6,HSTACK(5,OFFSET(K1,{0,1},0)),1)", "#VALUE!")]
    [TestCase("AGGREGATE(9,0,OFFSET(A1,{0;1},0),OFFSET(A1,{0;1},0))", "#VALUE!;#VALUE!")]
    [TestCase("INDEX(SORTBY({1;2},VSTACK(OFFSET(K1,{0},0),{#NULL!})),1)", "1")]
    [TestCase("INDEX(SORTBY({1;2},VSTACK(OFFSET(K2,{0},0),{#NULL!})),1)", "2")]
    [TestCase("INDEX(SORTBY({1;2},VSTACK({#DIV/0!},OFFSET(K8,{0},0))),1)", "1")]
    [TestCase("INDEX(SORTBY({1;2},VSTACK({#DIV/0!},OFFSET(K7,{0},0))),1)", "2")]
    [TestCase("INDEX(SORTBY({1;2},VSTACK({#VALUE!},OFFSET(K16,{0},0))),1)", "1")]
    [TestCase("INDEX(SORTBY({1;2},VSTACK(OFFSET(K16,{0},0),{#VALUE!})),1)", "1")]
    [TestCase("INDEX(SORTBY({1;2},VSTACK({#N/A},OFFSET(K43,{0},0))),1)", "1")]
    [TestCase("INDEX(SORTBY({1;2},VSTACK(OFFSET(K50,{0},0),{#N/A})),1)", "2")]
    [TestCase("INDEX(SORTBY({1;2},VSTACK(M1,OFFSET(K1,{0},0))),1)", "1")]
    [TestCase("INDEX(SORTBY({1;2},VSTACK(OFFSET(K1,{0},0),M1)),1)", "2")]
    [TestCase("SUM(UNIQUE(OFFSET(K1,{0;8},0)))", "2")]
    [TestCase("ROWS(UNIQUE(OFFSET(A1,{0;0;1},0)))", "2")]
    [TestCase("ROWS(UNIQUE(INDIRECT({\"A1\";\"B1\"})))", "1")]
    [TestCase("ROWS(UNIQUE(INDIRECT({\"A1\";\"A1:B2\"})))", "1")]
    [TestCase("ROWS(UNIQUE(INDIRECT({\"A1:A2\";\"B1:B2\"})))", "1")]
    [TestCase("ROWS(UNIQUE(INDIRECT({\"A1\";\"XFD1\"})))", "1")]
    [TestCase("ROWS(UNIQUE(INDIRECT({\"A1\";\"A2\"})))", "2")]
    [TestCase("ROWS(UNIQUE(INDIRECT({\"A1\";\"B2\"})))", "2")]
    [TestCase("UNIQUE(OFFSET(A1,{0;0;1},0),FALSE,TRUE)", "#VALUE!")]
    [TestCase("UNIQUE(OFFSET(A1,0,{0,0,2}),TRUE,TRUE)", "#CALC!")]
    [TestCase("UNIQUE(OFFSET(A1,{0;0},{0,1}),TRUE)", "#VALUE!;#VALUE!")]
    [TestCase("ROWS(UNIQUE(OFFSET(Other!A1,{0;0},0)))", "2")]
    [TestCase("ROWS(UNIQUE(INDIRECT({\"A1\";\"Data!A1\"})))", "2")]
    [TestCase("ROWS(UNIQUE(INDIRECT({\"Data!A1\";\"Data!A1\"})))", "2")]
    [TestCase("ARRAYTOTEXT(OFFSET(A1,{0;1;2},0,2))", "#CALC!")]
    [TestCase("ARRAYTOTEXT(OFFSET(A1,{0;1},0),5)", "#CALC!")]
    [TestCase("ARRAYTOTEXT(OFFSET(A1,{0;1;2},0,2),\"x\")", "#VALUE!")]
    [TestCase("ARRAYTOTEXT(OFFSET(A1,{0;1;2},0,2),NA())", "#N/A")]
    [TestCase("ARRAYTOTEXT(INDIRECT({\"A1\";\"A1,B1\"}))", "#CALC!")]
    [TestCase("ROUND(XIRR(OFFSET(H1,{0;1;2},0),J1:J3),9)", "1.214762914")]
    [TestCase("ROUND(XIRR({-5;3;4},OFFSET(J1,{0;1;2},0)),9)", "1.214762914")]
    [TestCase("XIRR(OFFSET(H1,{0;1;2},0,1,2),J1:J3)", "#VALUE!")]
    [TestCase("FREQUENCY(OFFSET(B1,{0;1},0),{12;25})", "1;1;0")]
    [TestCase("FREQUENCY(OFFSET(B1,{0,1;2,3},0),{12;25})", "1;1;2")]
    [TestCase("FREQUENCY(B1:B4,OFFSET(B1,{0;1},0))", "#VALUE!")]
    [TestCase("FREQUENCY({1;#N/A},OFFSET(B1,{0;1},0))", "#VALUE!")]
    [TestCase("FREQUENCY(1/0,OFFSET(B1,{0;1},0))", "#DIV/0!")]
    [TestCase("FREQUENCY(OFFSET(B1,{0;1},0),1/0)", "#DIV/0!")]
    [TestCase("FREQUENCY({1;2;3},VSTACK(OFFSET(A2,{0;2},0),2))", "#VALUE!")]
    [TestCase("FREQUENCY(B1:B4,N(OFFSET(B1,{0;1},0)))", "1;1;2")]
    [TestCase("ROUND(LINEST({1;2;4},{1;2;4},OFFSET(L4,{0;1;2},0),TRUE),9)", "1;1;1")]
    [TestCase("ROWS(LINEST({1;2;4},{1;2;4},OFFSET(A1,{0,1},0),OFFSET(A1,{0;1},0)))", "2")]
    [TestCase("LINEST(OFFSET(A1,{0;1;2},0),{1;2;4})", "#VALUE!")]
    [TestCase("AGGREGATE(9,4,A1,{1,2})", "#VALUE!,#VALUE!")]
    [Issue("366")]
    [Issue("401")]
    public void Function_keeps_or_reads_the_references_as_excel(string formula, string expected)
    {
        using var wb = CreateWorkbookWithReferences();
        Assert.AreEqual(expected, CalculateDynamic(wb, formula));
    }

    [Test]
    public void Unique_keeps_each_reference_of_a_spill_range()
    {
        // The result is not recorded. The spill range has a sheet, as a reference with the name of the sheet.
        using var wb = CreateWorkbook();
        wb.Worksheet(1).Cell("R1").SetDynamicFormulaA1("SEQUENCE(2)");
        Assert.AreEqual("2", CalculateDynamic(wb, "ROWS(UNIQUE(OFFSET(R1#,{0;0},0)))"));
    }

    // Excel 16 for Windows has the result for the unary plus. The other results are not recorded. They follow the rules of the
    // recorded results.
    [TestCase("SUM(+VSTACK(OFFSET(K1,{0;1},0),5))", "16")]
    [TestCase("VSTACK(OFFSET(A1,{0},0),5)", "#VALUE!;5")]
    [TestCase("LOOKUP(2,{1;2;3},OFFSET(B1,{0;1;2},0,2))", "20;30")]
    [TestCase("SORTBY({1;2;3},VSTACK(OFFSET(K25,{0},0),{#REF!},OFFSET(K23,{0},0)))", "3;2;1")]
    [TestCase("SORTBY({1;2;3},VSTACK(OFFSET(K31,{0},0),{#NAME?},OFFSET(K29,{0},0)))", "3;2;1")]
    [TestCase("SORTBY({1;2;3},VSTACK(OFFSET(K38,{0},0),{#NUM!},OFFSET(K36,{0},0)))", "3;2;1")]
    [TestCase("SORTBY({1;2;3},VSTACK(OFFSET(K45,{0},0),{#GETTING_DATA},OFFSET(K43,{0},0)))", "3;2;1")]
    [TestCase("ROW(VSTACK(OFFSET(K1,{0;1},0),G1))", "1;2;#VALUE!")]
    [TestCase("SUMIF(A1,1,VSTACK(OFFSET(K1,{0;1},0),G1))", "1;10;#VALUE!")]
    [TestCase("MAP(VSTACK(OFFSET(K1,{0;1},0),G1),LAMBDA(x,ISOMITTED(x)))", "FALSE;FALSE;FALSE")]
    [TestCase("REDUCE(0,VSTACK(OFFSET(K1,{0;1},0),G1),LAMBDA(a,x,a+ISOMITTED(x)))", "0")]
    [TestCase("AGGREGATE(9,4,A1,{1,2},{1;#N/A})", "#VALUE!,#VALUE!;#N/A,#N/A")]
    [TestCase("AGGREGATE(9,4,A1,1/0,{1,#N/A})", "#DIV/0!,#DIV/0!")]
    [TestCase("AGGREGATE(9,4,1/0,{1,#N/A})", "#DIV/0!,#DIV/0!")]
    [TestCase("AGGREGATE(9,4,A1,{1,#N/A},1/0)", "#DIV/0!,#N/A")]
    [TestCase("VLOOKUP(2,HSTACK({1;2},OFFSET(K1,{0;1},0)),{1,2},FALSE)", "2,10")]
    [TestCase("SUM(VLOOKUP(2,HSTACK({1;2},OFFSET(K1,{0;1},0)),{1,2},FALSE))", "12")]
    [TestCase("VLOOKUP(2,HSTACK({1;2},OFFSET(K1,{0;1},0)),{2},FALSE)", "10")]
    [TestCase("HLOOKUP(2,VSTACK({1,2},OFFSET(K1,0,{0,1})),{1;2},FALSE)", "2;1000")]
    [TestCase("XLOOKUP({1;2},{1;2},HSTACK(OFFSET(K1,{0;1},0),{5;6}))", "1;10")]
    [TestCase("TAKE(OFFSET(K1,{0;1},0),{1;2})", "1;1")]
    [TestCase("SUM(XLOOKUP(5,{1},{2},OFFSET(K1,{0},0)))", "1")]
    [TestCase("SUM(XLOOKUP(5,{1},{2},VSTACK(OFFSET(K1,{0},0))))", "1")]
    [TestCase("SUM(XLOOKUP(5,{1},{2},OFFSET(K1,{0;1},0)))", "11")]
    [TestCase("XLOOKUP(5,{1},{2},OFFSET(K1,{0;1},0))", "#VALUE!;#VALUE!")]
    [TestCase("AGGREGATE(14,4,OFFSET(K1,{0;1},0),{1;2})", "#VALUE!;#VALUE!")]
    [TestCase("ISREF(XLOOKUP(5,{1},{2},OFFSET(K1,{0},0)))", "TRUE")]
    [TestCase("XLOOKUP({5;6},{1},{2},OFFSET(K1,{0},0))", "1;1")]
    [TestCase("XLOOKUP({5;6},{1},{2},OFFSET(K1,{0;1},0))", "#VALUE!;#VALUE!")]
    [TestCase("BYROW(OFFSET(K1,{0;1},0),LAMBDA(r,SUM(r)))", "1;10")]
    [TestCase("BYCOL(OFFSET(K1,{0;1},0),LAMBDA(r,SUM(r)))", "11")]
    [TestCase("FILTER({5;6},OFFSET(K1,{0;1},0))", "#VALUE!")]
    [TestCase("ROW(XLOOKUP(3,{1;2;3},VSTACK(OFFSET(K1,{0;1},0),G1)))", "#VALUE!")]
    [TestCase("LAMBDA(x,ISOMITTED(x))(XLOOKUP(3,{1;2;3},VSTACK(OFFSET(K1,{0;1},0),G1)))", "FALSE")]
    [TestCase("XLOOKUP(3,{1;2;3},VSTACK(OFFSET(K1,{0;1},0),5))", "5")]
    [TestCase("ARRAYTOTEXT(OFFSET(A1,{0},0))", "#CALC!")]
    [TestCase("ARRAYTOTEXT(TAKE(VSTACK(5,OFFSET(K1,{0;1},0)),1))", "5")]
    [TestCase("ARRAYTOTEXT(OFFSET(A1,{-1;-1},0))", "#REF!, #REF!")]
    [TestCase("AGGREGATE(14,6,TAKE(VSTACK(5,OFFSET(K1,{0;1},0)),1),1)", "5")]
    [TestCase("FREQUENCY({1;2;3},TAKE(VSTACK(2,OFFSET(K1,{0;1},0)),1))", "2;1")]
    [TestCase("SUM(EXPAND(OFFSET(K1,{0;1},0),3,1,1000))", "1011")]
    [TestCase("SUM(WRAPROWS(OFFSET(K1,{0;1;2},0),2,1000))", "1111")]
    [TestCase("N(TRANSPOSE(OFFSET(K1,{0;1},0)))", "1,10")]
    [TestCase("N(DROP(OFFSET(K1,{0;1},0),1))", "10")]
    [TestCase("N(CHOOSECOLS(OFFSET(K1,0,{0,1}),-1,1))", "1000,1")]
    [TestCase("N(FILTER(OFFSET(K1,{0;1},0),{0;1}))", "10")]
    [TestCase("N(SORT(OFFSET(K1,{1;0},0)))", "1;10")]
    [TestCase("N(SORT(OFFSET(K1,{0;1},0),,-1))", "10;1")]
    [TestCase("N(SORT(VSTACK(5,OFFSET(K1,{1;0},0))))", "5;1;10")]
    [TestCase("SUM(TOROW(VSTACK(OFFSET(K1,{0;1},0),{#N/A}),2))", "11")]
    [TestCase("COLUMNS(TOROW(HSTACK(OFFSET(K1,{0;1},0),{1;2}),3))", "4")]
    [TestCase("TOCOL(OFFSET(A1,{-1;-1},0),2)", "#CALC!")]
    [TestCase("N(HSTACK(OFFSET(K1,{0;1},0),{7}))", "1,7;10,#N/A")]
    [TestCase("XLOOKUP(2,{1,2},OFFSET(K1,0,{0,1}))", "1000")]
    [TestCase("XLOOKUP(2,{1;2},HSTACK({5;6},OFFSET(K1,{0;1},0)))", "6,#VALUE!")]
    [TestCase("VLOOKUP({1;2},HSTACK({1;2},OFFSET(K1,{0;1},0)),2,FALSE)", "1;10")]
    [TestCase("SUM(LAMBDA(x,VSTACK(OFFSET(K1,{0;1},0),x))(5))", "16")]
    [TestCase("SUM(MAP(VSTACK(OFFSET(K1,{0;1},0),5),LAMBDA(x,SUM(x))))", "16")]
    [TestCase("@VSTACK(OFFSET(K1,{1;0},0),5)", "10")]
    [TestCase("GROUPBY({1;1},OFFSET(K1,{0;1},0),SUM,0,0)", "1,11")]
    [TestCase("SUM(LAMBDA(f,x,f(f,x,VSTACK(OFFSET(K1,{0;1},0),5)))(LAMBDA(f,n,a,IF(n=0,a,f(f,n-1,TRANSPOSE(a)))),150))", "16")]
    [TestCase("AGGREGATE(9,4,A1,{1;#N/A})", "#VALUE!;#N/A")]
    [Issue("401")]
    public void Function_that_moves_items_keeps_the_references(string formula, string expected)
    {
        using var wb = CreateWorkbookWithReferences();
        Assert.AreEqual(expected, CalculateDynamic(wb, formula));
    }

    [TestCase("SUM({0})")]
    [TestCase("COUNT({0})")]
    [TestCase("SUMPRODUCT({0})")]
    [TestCase("LARGE({0},1)")]
    [TestCase("SUMIF({0},\">1\")")]
    [TestCase("{0}*2")]
    [TestCase("IFERROR({0},7)")]
    [TestCase("MATCH(10,{0},0)")]
    [TestCase("MAP({0},LAMBDA(x,ROW(x)))")]
    [TestCase("MAP({{1}},LAMBDA(x,TAKE({0},1)))")]
    [Issue("401")]
    public void Part_of_an_array_with_only_references_has_the_result_of_the_references(string formula)
    {
        using var wb = CreateWorkbookWithReferences();
        var expected = CalculateDynamic(wb, string.Format(formula, "OFFSET(K1,{0;1},0)"));
        Assert.AreEqual(expected, CalculateDynamic(wb, string.Format(formula, "DROP(VSTACK(5,OFFSET(K1,{0;1},0)),1)")));
    }

    [Test]
    [CancelAfter(20_000)]
    [Issue("401")]
    public void Unique_does_not_compare_each_reference_to_a_different_sheet_with_all_others()
    {
        using var wb = CreateWorkbookWithReferences();
        Assert.AreEqual("50000", CalculateDynamic(wb, "ROWS(UNIQUE(OFFSET(Other!A1,SEQUENCE(50000)-1,0)))"));
    }

    // The errors #N/A and #CALC! and a reference to the first row have no order without a cycle. The second result is not recorded.
    [TestCase("SORT(VSTACK(D1,OFFSET(A1,{0},0),D2))")]
    [TestCase("SORT(VSTACK(D2,OFFSET(A1,{0},0),D1))")]
    [Issue("401")]
    public void Sort_with_a_cycle_of_errors_and_references_merges_the_sorted_runs(string formula)
    {
        using var wb = CreateWorkbook();
        wb.Worksheet(1).Cell("D1").Value = XLError.NoValueAvailable;
        wb.Worksheet(1).Cell("D2").Value = XLError.Calculation;
        Assert.AreEqual("#CALC!;#VALUE!;#N/A", CalculateDynamic(wb, formula));
    }

    [Test]
    public void Count_of_visible_rows_changes_with_the_filter()
    {
        using var wb = CreateWorkbook();
        var ws = wb.Worksheet(1);
        ws.Cell("F1").FormulaA1 = "SUMPRODUCT(SUBTOTAL(103,OFFSET(A1,ROW(A1:A6)-ROW(A1),0))*(A1:A6>2))";
        Assert.AreEqual(4, ws.Cell("F1").Value);

        ws.Row(4).Hide();
        wb.RecalculateAllFormulas();
        Assert.AreEqual(3, ws.Cell("F1").Value);
    }

    [Test]
    public void Sum_over_sheets_reads_each_sheet()
    {
        using var wb = CreateWorkbook();
        wb.Worksheet(1).CopyTo("Second").Cell("A3").Value = 100;
        var ws = wb.Worksheet(1);
        ws.Cell("H1").InsertData(new[] { "Data", "Second" });
        ws.Cell("F1").FormulaA1 = "SUMPRODUCT(SUMIF(INDIRECT(\"'\"&H1:H2&\"'!A1:A6\"),\">2\"))";
        Assert.AreEqual(18 + 115, ws.Cell("F1").Value);
    }

    private static string CalculateDynamic(XLWorkbook wb, string formula)
    {
        var cell = wb.Worksheet(1).Cell("F1");
        cell.SetDynamicFormulaA1(formula);
        _ = cell.Value;
        var spill = cell.Worksheet.Range(cell.FormulaReference!).Rows();
        return string.Join(";", spill.Select(row => string.Join(",", row.Cells().Select(x => x.GetString()))));
    }

    private static XLWorkbook CreateWorkbookWithReferences()
    {
        var wb = CreateWorkbook();
        wb.AddWorksheet("Other");
        var ws = wb.Worksheet(1);
        ws.Cell("H1").InsertData(new[] { -5, 3, 4 });
        ws.Cell("J1").InsertData(new[] { 45000, 45100, 45200 });
        ws.Cell("K1").InsertData(new[] { 1, 10, 100 });
        ws.Cell("K9").Value = 1;
        ws.Cell("L1").InsertData(new[] { 1000, 10000 });
        ws.Cell("L4").InsertData(new[] { true, false, true });
        ws.Cell("M1").Value = XLError.Calculation;
        return wb;
    }

    private static XLWorkbook CreateWorkbook()
    {
        var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Data");
        ws.Cell("A1").InsertData(Enumerable.Range(1, 6));
        ws.Cell("B1").InsertData(Enumerable.Range(1, 6).Select(x => 10 * x));
        ws.Cell("C1").Value = "x";
        return wb;
    }
}
