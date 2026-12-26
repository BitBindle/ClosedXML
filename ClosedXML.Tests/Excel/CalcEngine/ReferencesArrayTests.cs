using System.Globalization;
using System.Linq;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

/// <summary>
/// <c>OFFSET</c> and <c>INDIRECT</c> with an array in an argument of one value. Results without a comment are recorded results
/// of Excel in the repository DnaCalc/DnaCalc.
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
    [TestCase("SUMPRODUCT(SUMIFS(OFFSET(B1,{0;1},0,2),OFFSET(A1,{0;1},0,2),\">1\"))", "70")] // Not recorded
    [TestCase("SUMPRODUCT(SUBTOTAL(3,OFFSET(A1,ROW(A1:A3)-ROW(A1),0))*(A1:A3>1))", "2")] // Not recorded
    [TestCase("SUM(OFFSET(A1,{0,1,2},0))", "1")]
    [TestCase("SUM(OFFSET(A1,{0;1},0,2))", "3")]
    [TestCase("ROWS(OFFSET(A1,{0;1;2},0))", "1")]
    [TestCase("ISREF(OFFSET(A1,{0;1},0))", "TRUE")]
    [TestCase("SUMPRODUCT(ROW(OFFSET(A1,{0;1},0)))", "1")]
    [TestCase("OFFSET(A2,{0;1},0)", "2")] // Not recorded
    [TestCase("@OFFSET(A2,{0;1},0)", "2")] // Not recorded
    [TestCase("-OFFSET(A2,{0;1},0)", "-2")] // Not recorded
    [TestCase("SUMPRODUCT(OFFSET(A1,{0;1},0,2)*1)", "3")] // Not recorded
    [TestCase("SUM(A1:OFFSET(A1,{1;2},0))", "3")] // Not recorded
    [TestCase("SUM(INDEX(OFFSET(A1,{0;1},0,2),2))", "2")] // Not recorded
    public void Normal_formula_has_the_result_of_excel(string formula, string expected)
    {
        using var wb = CreateWorkbook();
        var cell = wb.Worksheet(1).Cell("F1");
        cell.FormulaA1 = formula;
        Assert.AreEqual(expected, cell.Value.ToString(CultureInfo.InvariantCulture));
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
    [TestCase("AND(OFFSET(A1,{0;1;2},0,2))", "#N/A")]
    [TestCase("ISERROR(OFFSET(A1,{0;1;2},0,2))", "TRUE;TRUE;TRUE")]
    [TestCase("IFERROR(OFFSET(A1,{0;1;2},0,2),0)", "0;0;0")]
    [TestCase("RANK(1,OFFSET(A1,{0;1;2},0,2))", "2;#N/A;#N/A")]
    [TestCase("COUNTIFS(OFFSET(A1,{0;1;2},0,2),\">1\")", "1;2;2")]
    [TestCase("INDEX(OFFSET(A1,{0;1;2},0,2),2,1)", "2;3;4")]
    [TestCase("REDUCE(0,OFFSET(A1,{0;1;2},0,2),LAMBDA(a,v,a+v))", "6;9")]
    [TestCase("T(OFFSET(A1,{0;1;2},0,2))", ";;")]
    [TestCase("AGGREGATE(9,0,A1:A2,OFFSET(A1,{0;1;2},0,2))", "6;8;10")]
    [TestCase("AGGREGATE(9,0,OFFSET(A1,{0;1;2},0,2))", "#VALUE!")]
    [TestCase("ROW(OFFSET(OFFSET(A1,{0;1},0),1,0))", "2;3")]
    [TestCase("SUM(VSTACK(OFFSET(A1,{0;1},0),1000))", "1003")] // Recorded with different cells
    [TestCase("SUM(XLOOKUP(2,{1;2},OFFSET(B1,{0;1},0)))", "20")] // Recorded with different cells
    [TestCase("LOOKUP(2,{1;2},OFFSET(B1,{0;1},0))", "20")] // Not recorded
    [TestCase("OFFSET(A1,{0;-1},0)", "#VALUE!;#REF!")] // Not recorded
    [TestCase("SUBTOTAL(9,OFFSET(A1,{0;-1},0))", "1;#REF!")] // Not recorded
    [TestCase("COUNTIF(OFFSET(A1,{0;1},0,2),{\">1\",\">2\"})", "1,0;2,1")] // Not recorded
    [TestCase("COUNTIF(OFFSET(A1,{0;1},0,2),{1;2;3})", "1;1;#N/A")] // Not recorded
    public void Dynamic_array_formula_has_the_result_of_excel(string formula, string expected)
    {
        using var wb = CreateWorkbook();
        var cell = wb.Worksheet(1).Cell("F1");
        cell.SetDynamicFormulaA1(formula);
        _ = cell.Value;
        var spill = cell.Worksheet.Range(cell.FormulaReference!).Rows();
        Assert.AreEqual(expected, string.Join(";", spill.Select(row => string.Join(",", row.Cells().Select(x => x.GetString())))));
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
