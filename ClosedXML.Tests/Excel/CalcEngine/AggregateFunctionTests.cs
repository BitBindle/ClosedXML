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
public class AggregateFunctionTests
{
    // The examples of the Microsoft pages of the functions.
    [TestCase("AGGREGATE(4,6,A1:A11)", "96")]
    [TestCase("AGGREGATE(14,6,A1:A11,3)", "72")]
    [TestCase("AGGREGATE(15,6,A1:A11)", "#VALUE!")]
    [TestCase("AGGREGATE(12,6,A1:A11,B1:B11)", "68")]
    [TestCase("CEILING.PRECISE(4.3)", "5")]
    [TestCase("CEILING.PRECISE(-4.3)", "-4")]
    [TestCase("CEILING.PRECISE(4.3,2)", "6")]
    [TestCase("CEILING.PRECISE(4.3,-2)", "6")]
    [TestCase("CEILING.PRECISE(-4.3,2)", "-4")]
    [TestCase("CEILING.PRECISE(-4.3,-2)", "-4")]
    [TestCase("FLOOR.PRECISE(-3.2,-1)", "-4")]
    [TestCase("FLOOR.PRECISE(3.2,1)", "3")]
    [TestCase("FLOOR.PRECISE(-3.2,1)", "-4")]
    [TestCase("FLOOR.PRECISE(3.2,-1)", "3")]
    [TestCase("FLOOR.PRECISE(3.2)", "3")]
    [TestCase("MUNIT(3)", "1|0|0;0|1|0;0|0|1")]
    public void Result_is_same_as_in_documentation(string formula, string expected)
    {
        Assert.AreEqual(expected, Calculate(formula));
    }

    [TestCase("AGGREGATE(1,4,D1:D4)", "2.25")]
    [TestCase("AGGREGATE(2,4,D1:D4)", "4")]
    [TestCase("AGGREGATE(3,4,D1:D4)", "4")]
    [TestCase("AGGREGATE(4,4,D1:D4)", "4")]
    [TestCase("AGGREGATE(5,4,D1:D4)", "1")]
    [TestCase("AGGREGATE(6,4,D1:D4)", "16")]
    [TestCase("AGGREGATE(7,4,D1:D4)", "1.258305739")]
    [TestCase("AGGREGATE(8,4,D1:D4)", "1.089724736")]
    [TestCase("AGGREGATE(9,4,D1:D4)", "9")]
    [TestCase("AGGREGATE(10,4,D1:D4)", "1.583333333")]
    [TestCase("AGGREGATE(11,4,D1:D4)", "1.1875")]
    [TestCase("AGGREGATE(12,4,D1:D4)", "2")]
    [TestCase("AGGREGATE(13,4,D1:D4)", "2")]
    [TestCase("AGGREGATE(14,4,D1:D4,2)", "2")]
    [TestCase("AGGREGATE(15,4,D1:D4,2)", "2")]
    [TestCase("AGGREGATE(16,4,D1:D4,0.5)", "2")]
    [TestCase("AGGREGATE(17,4,D1:D4,1)", "1.75")]
    [TestCase("AGGREGATE(18,4,D1:D4,0.5)", "2")]
    [TestCase("AGGREGATE(19,4,D1:D4,1)", "1.25")]
    [TestCase("AGGREGATE(17,4,D1:D4,5)", "#NUM!")]
    [TestCase("AGGREGATE(14,4,D1:D4,{1;4})", "4;1")]
    [TestCase("AGGREGATE(15,4,D1:D4,5)", "#NUM!")]
    [TestCase("AGGREGATE(14,6,D1:D4/(D1:D4>1),1)", "4")]
    [TestCase("AGGREGATE(15,4,D1:D4/(D1:D4>1),{1;2})", "#DIV/0!;#DIV/0!")]
    [TestCase("AGGREGATE(14,4,A1:A11,1)", "#DIV/0!")]
    [TestCase("AGGREGATE(9,4,A1:A11)", "#DIV/0!")]
    [TestCase("AGGREGATE(9,2,A1:A11)", "462")]
    [TestCase("AGGREGATE(2,4,A1:A11)", "9")]
    [TestCase("AGGREGATE(3,4,A1:A11)", "11")]
    [TestCase("AGGREGATE(3,6,A1:A11)", "9")]
    [TestCase("AGGREGATE(6,4,D1:D2,D3:D4)", "16")]
    [TestCase("AGGREGATE(16,,D1:D4,0.5)", "2")]
    [TestCase("AGGREGATE(9.9,4.9,D1:D4)", "9")]
    [TestCase("AGGREGATE({9;4},4,D1:D4)", "9;4")]
    [TestCase("AGGREGATE(0,1,D1)", "#VALUE!")]
    [TestCase("AGGREGATE(20,1,D1)", "#VALUE!")]
    [TestCase("AGGREGATE(1,8,D1)", "#VALUE!")]
    [TestCase("AGGREGATE(1,-1,D1)", "#VALUE!")]
    [TestCase("AGGREGATE(\"x\",1,D1)", "#VALUE!")]
    [TestCase("AGGREGATE(9,1,5)", "#VALUE!")]
    [TestCase("AGGREGATE(9,1,NA())", "#N/A")]
    [TestCase("AGGREGATE(1,4,Z1:Z3)", "#DIV/0!")]
    [TestCase("AGGREGATE(13,4,B1:B3)", "#N/A")]
    [TestCase("CEILING.PRECISE(4.3,0)", "0")]
    [TestCase("CEILING.PRECISE(\"x\")", "#VALUE!")]
    [TestCase("CEILING.PRECISE({1.5;2.5})", "2;3")]
    [TestCase("CEILING.PRECISE(1.7E308,1E308)", "#NUM!")]
    [TestCase("FLOOR.PRECISE(3.2,0)", "0")]
    [TestCase("MUNIT(0)", "#VALUE!")]
    [TestCase("MUNIT(-1)", "#VALUE!")]
    [TestCase("MUNIT(1E9)", "#VALUE!")]
    [TestCase("MUNIT(\"x\")", "#VALUE!")]
    [TestCase("MUNIT(NA())", "#N/A")]
    [TestCase("SUM(MMULT(MUNIT(2),{1,2;3,4}))", "10")]
    [TestCase("ROWS(RANDARRAY(3,2))&COLUMNS(RANDARRAY(3,2))", "32")]
    [TestCase("ROWS(RANDARRAY())", "1")]
    [TestCase("RANDARRAY(2,2,5,5,TRUE)", "5|5;5|5")]
    [TestCase("AND(RANDARRAY(100,10,2,4)>=2,RANDARRAY(100,10,2,4)<=4)", "TRUE")]
    [TestCase("SUM(--(MOD(RANDARRAY(100,1,-3,3,TRUE),1)<>0))", "0")]
    [TestCase("AND(ABS(RANDARRAY(100,10,-1E308,1E308))<=1E308)", "TRUE")]
    [TestCase("RANDARRAY(1,1,2,1)", "#VALUE!")]
    [TestCase("RANDARRAY(1,1,0.5,2,TRUE)", "#VALUE!")]
    [TestCase("RANDARRAY(0)", "#CALC!")]
    [TestCase("RANDARRAY(-1)", "#VALUE!")]
    [TestCase("RANDARRAY(1048577)", "#VALUE!")]
    [TestCase("RANDARRAY(1,NA())", "#N/A")]
    public void Function_gives_result(string formula, string expected)
    {
        Assert.AreEqual(expected, Calculate(formula));
    }

    [TestCase(0, 40)]
    [TestCase(1, 30)]
    [TestCase(2, 40)]
    [TestCase(3, 30)]
    [TestCase(4, 1040)]
    [TestCase(5, 1030)]
    [TestCase(6, 1040)]
    [TestCase(7, 1030)]
    public void Option_selects_rows_and_nested_functions(int option, double expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("X1").Value = 100;
        ws.Cell("X2").Value = 900;
        ws.Cell("A1").Value = 10;
        ws.Cell("A2").Value = 30;
        ws.Cell("A3").FormulaA1 = "SUBTOTAL(9,X1)";
        ws.Cell("A4").FormulaA1 = "0+AGGREGATE(9,4,X2)";
        ws.Row(1).Hide();
        ws.Cell("C10").FormulaA1 = $"AGGREGATE(9,{option},A1:A4)";
        ws.Cell("C11").FormulaA1 = $"AGGREGATE(14,{option},A1:A4,1)";
        Assert.AreEqual(expected, ws.Cell("C10").Value);
        Assert.AreEqual(option < 4 ? 30 : 900, ws.Cell("C11").Value);
    }

    [Test]
    public void Mark_of_dependents_after_hide_of_row_changes_result([Values(1, 3, 5, 7)] int option)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = 10;
        ws.Cell("A2").Value = 30;
        ws.Cell("C10").FormulaA1 = $"AGGREGATE(9,{option},A1:A2)";
        Assert.AreEqual(40, ws.Cell("C10").Value);

        // A hide of a row does not set a value of a cell.
        ws.Row(2).Hide();
        Assert.AreEqual(40, ws.Cell("C10").Value);

        wb.MarkDependentsDirty(ws.Row(2));
        Assert.AreEqual(10, ws.Cell("C10").Value);
    }

    // The difference of the two numbers is more than the largest number.
    [TestCase("AGGREGATE(16,4,A1:A2,{0.5;0.25})", 0, -8.5E+307)]
    [TestCase("AGGREGATE(17,4,A1:A2,{2;1})", 0, -8.5E+307)]
    [TestCase("AGGREGATE(18,4,A1:A2,{0.5;0.4})", 0, -1.02E+308)]
    [TestCase("AGGREGATE(19,4,A1:A2,{2;2})", 0, 0)]
    [TestCase("PERCENTILE.INC(A1:A2,{0.5;0.25})", 0, -8.5E+307)]
    [TestCase("QUARTILE.INC(A1:A2,{2;1})", 0, -8.5E+307)]
    [TestCase("MAP({0.5;0.25},LAMBDA(k,AGGREGATE(16,4,A1:A2,k)))", 0, -8.5E+307)]
    public void Number_between_very_large_numbers_is_finite(string formula, double first, double second)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = -1.7E+308;
        ws.Cell("A2").Value = 1.7E+308;
        ws.Cell("C1").SetDynamicFormulaA1(formula);
        Assert.AreEqual(first, ws.Cell("C1").Value);
        Assert.That(ws.Cell("C2").GetDouble(), Is.EqualTo(second).Within(1E-12).Percent);
    }

    [TestCase("MAP({1;2},LAMBDA(x,x*1E308*10))", "#NUM!;#NUM!")]
    [TestCase("SCAN(1E308,{1;2},LAMBDA(a,b,a*10))", "#NUM!;#NUM!")]
    [TestCase("BYROW({1;2},LAMBDA(x,EXP(x*1000)))", "#NUM!;#NUM!")]
    [TestCase("MAKEARRAY(2,1,LAMBDA(r,c,SUM(1.7E308,1.7E308)))", "#NUM!;#NUM!")]
    [TestCase("MAP({1;2},LAMBDA(x,MMULT(1E308,1E308)))", "#NUM!;#NUM!")]
    [TestCase("MAP({1;2},LAMBDA(x,AGGREGATE(12,4,A1:A2)))", "#NUM!;#NUM!")]
    [TestCase("GROUPBY({1;2},{1.7E308;1.7E308},_xleta.SUM)", "1|1.7E+308;2|1.7E+308;Total|#NUM!")]
    public void Result_that_is_not_finite_is_error(string formula, string expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Range("A1:A2").Value = 1.7E+308;
        ws.Cell("K20").SetDynamicFormulaA1(formula);
        ws.RecalculateAllFormulas();
        Assert.AreEqual(expected, SpilledText.Get(ws, "K20"));
    }

    [TestCase("RANDARRAY(100,10,-1.7E308,1.7E308,TRUE)")]
    [TestCase("RANDARRAY(100,10,-1.7E308,1.7E308)")]
    [TestCase("MAKEARRAY(100,10,LAMBDA(r,c,RANDBETWEEN(-1.7E308,1.7E308)))")]
    public void Random_number_between_very_large_limits_has_different_values(string formula)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").SetDynamicFormulaA1(formula);
        var numbers = ws.Range("A1:J100").Cells().Select(cell => cell.GetDouble()).ToList();
        Assert.That(numbers.Distinct().Count(), Is.GreaterThan(900));
        Assert.That(numbers.Count(number => number < 0), Is.InRange(300, 700));
    }

    [Test]
    public void Subtotal_ignores_cell_with_aggregate()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = 10;
        ws.Cell("A2").FormulaA1 = "AGGREGATE(9,4,A1:A1)";
        ws.Cell("B1").FormulaA1 = "SUBTOTAL(9,A1:A2)";
        Assert.AreEqual(10, ws.Cell("B1").Value);
    }

    [Test]
    public void Change_of_filter_changes_result()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new object[] { "Header", 1, 2, 4 });
        ws.Cell("C10").FormulaA1 = "AGGREGATE(9,5,A2:A4)";
        ws.Cell("C11").FormulaA1 = "AGGREGATE(9,4,A2:A4)";
        Assert.AreEqual(7, ws.Cell("C10").Value);

        ws.Range("A1:A4").SetAutoFilter().Column(1).GreaterThan(1);
        Assert.AreEqual(6, ws.Cell("C10").Value);
        Assert.AreEqual(7, ws.Cell("C11").Value);

        ws.AutoFilter.Clear();
        Assert.AreEqual(7, ws.Cell("C10").Value);
    }

    [Test]
    public void Array_form_changes_with_cells()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new[] { 1, 2, 3 });
        ws.Cell("C1").FormulaA1 = "AGGREGATE(14,6,A1:A3,C2)";
        ws.Cell("C2").Value = 1;
        Assert.AreEqual(3, ws.Cell("C1").Value);

        ws.Cell("C2").Value = 2;
        Assert.AreEqual(2, ws.Cell("C1").Value);

        ws.Cell("A1").Value = 9;
        Assert.AreEqual(3, ws.Cell("C1").Value);
    }

    [Test]
    public void Full_sheet_is_fast()
    {
        using var wb = new XLWorkbook();
        CreateSheet(wb);
        var other = wb.AddWorksheet();
        other.Cell("A1").FormulaA1 = "AGGREGATE(9,7,Sheet1!A:XFD)";
        other.Cell("A2").FormulaA1 = "AGGREGATE(14,6,Sheet1!A:XFD,1)";
        var watch = Stopwatch.StartNew();
        Assert.AreEqual(462 + 847 + 9, other.Cell("A1").Value);
        Assert.AreEqual(100, other.Cell("A2").Value);
        Assert.That(watch.Elapsed, Is.LessThan(TimeSpan.FromSeconds(20)));
    }

    [Test]
    public void Random_array_changes_with_each_calculation()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").FormulaA1 = "RANDARRAY()";
        var first = ws.Cell("A1").Value.GetNumber();
        wb.RecalculateAllFormulas();
        Assert.AreNotEqual(first, ws.Cell("A1").Value.GetNumber());
        Assert.That(first, Is.InRange(0, 1));
    }

    [TestCase("AGGREGATE(9,4,D1:D4)", "_xlfn.AGGREGATE(9,4,D1:D4)", "9")]
    [TestCase("AGGREGATE(14,4,D1:D4,{1,2})", "_xlfn.AGGREGATE(14,4,D1:D4,{1,2})", "4|2")]
    [TestCase("MUNIT(2)", "_xlfn.MUNIT(2)", "1|0;0|1")]
    [TestCase("RANDARRAY(1,2,3,3)", "_xlfn.RANDARRAY(1,2,3,3)", "3|3")]
    [TestCase("CEILING.PRECISE(D4+0.5)", "_xlfn.CEILING.PRECISE(D4+0.5)", "5")]
    [TestCase("FLOOR.PRECISE(D4+0.5)", "_xlfn.FLOOR.PRECISE(D4+0.5)", "4")]
    public void Saved_formula_has_prefix_and_loads(string formula, string stored, string expected)
    {
        using var stream = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = CreateSheet(wb);
            ws.Cell("K20").SetDynamicFormulaA1(formula);
            ws.Cell("H1").FormulaA1 = formula;
            wb.SaveAs(stream);
        }

        stream.Position = 0;
        using (var wb = new XLWorkbook(stream))
        {
            var ws = wb.Worksheet(1);
            Assert.AreEqual(stored, ws.Cell("K20").FormulaA1);
            Assert.AreEqual(stored, ws.Cell("H1").FormulaA1);
            wb.RecalculateAllFormulas();
            Assert.AreEqual(expected, SpilledText.Get(ws, "K20"));
            Assert.AreEqual(expected.Split('|', ';')[0], ws.Cell("H1").Value.ToString(CultureInfo.InvariantCulture));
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
        ws.Cell("A1").InsertData(new object[] { XLError.DivisionByZero, 72, 30, XLError.NumberInvalid, 31, 96, 32, 81, 33, 53, 34 });
        ws.Cell("B1").InsertData(new[] { 82, 65, 95, 63, 53, 71, 55, 83, 100, 91, 89 });
        ws.Cell("D1").InsertData(new[] { 1, 2, 2, 4 });
        return ws;
    }
}
