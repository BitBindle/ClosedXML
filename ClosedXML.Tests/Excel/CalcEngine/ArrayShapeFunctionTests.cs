using System;
using System.IO;
using System.Linq;
using System.Threading;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

/// <summary>
/// Tests for the functions that change the shape of an array. The sheet has the examples of the Microsoft documentation:
/// <c>A2:C4</c> has the numbers 1 to 9, <c>E2:H4</c> has names and two blank cells, <c>J2:P2</c> has letters.
/// </summary>
[TestFixture]
[SetCulture("en-US")]
[Issue("20")]
public class ArrayShapeFunctionTests
{
    // TAKE
    [TestCase("TAKE(A2:C4,2)", "1,2,3;4,5,6")]
    [TestCase("TAKE(A2:C4,,2)", "1,2;4,5;7,8")]
    [TestCase("TAKE(A2:C4,-2)", "4,5,6;7,8,9")]
    [TestCase("TAKE(A2:C4,2,2)", "1,2;4,5")]
    [TestCase("TAKE(A2:C4,-1,-2)", "8,9")]
    [TestCase("TAKE({1,2;3,4},-1,1)", "3")]
    [TestCase("TAKE({1,2;3,4},1.9)", "1,2")]
    [TestCase("TAKE(A2:C4,9,-9)", "1,2,3;4,5,6;7,8,9")]
    [TestCase("TAKE(A2:C4,)", "1,2,3;4,5,6;7,8,9")]
    [TestCase("TAKE(5,1)", "5")]
    [TestCase("TAKE(A2:C4,0)", "#CALC!")]
    [TestCase("TAKE(A2:C4,1,0)", "#CALC!")]
    [TestCase("TAKE(A2:C4,Z1)", "#CALC!")] // A blank cell is 0
    [TestCase("TAKE(A2:C4,\"a\")", "#VALUE!")]
    [TestCase("TAKE(A2:C4,1,#REF!)", "#REF!")]
    [TestCase("TAKE(NA(),1)", "#N/A")]
    [TestCase("TAKE((A2,B3),1)", "#VALUE!")]
    [TestCase("TAKE(A2:C4,{1;-1})", "1;7")] // One value for each number
    [TestCase("ROWS(TAKE(A:A,-5))", "5")]
    // DROP
    [TestCase("DROP(A2:C4,2)", "7,8,9")]
    [TestCase("DROP(A2:C4,,2)", "3;6;9")]
    [TestCase("DROP(A2:C4,-2)", "1,2,3")]
    [TestCase("DROP(A2:C4,2,2)", "9")]
    [TestCase("DROP({1,2,3;4,5,6},1,-1)", "4,5")]
    [TestCase("DROP(A2:C4,0,1)", "2,3;5,6;8,9")]
    [TestCase("DROP(A2:C4,0)", "1,2,3;4,5,6;7,8,9")]
    [TestCase("DROP(A2:C4,Z1)", "1,2,3;4,5,6;7,8,9")]
    [TestCase("DROP(A2:C4,3)", "#CALC!")]
    [TestCase("DROP(A2:C4,,-4)", "#CALC!")]
    [TestCase("DROP(A2:C4,NA())", "#N/A")]
    [TestCase("DROP(#REF!,1)", "#REF!")]
    // CHOOSECOLS
    [TestCase("CHOOSECOLS(A2:C4,1,3,1)", "1,3,1;4,6,4;7,9,7")]
    [TestCase("CHOOSECOLS(A2:C4,-1,-2)", "3,2;6,5;9,8")]
    [TestCase("CHOOSECOLS(A2:C4,{3,1},2)", "3,1,2;6,4,5;9,7,8")]
    [TestCase("CHOOSECOLS(A2:C4,A2:A2,\"2\")", "1,2;4,5;7,8")]
    [TestCase("CHOOSECOLS({1,2;3,4},2.9)", "2;4")]
    [TestCase("CHOOSECOLS({1,2,3},{2;3})", "2,3")]
    [TestCase("CHOOSECOLS({1,2,3},{1,2;2,3})", "#VALUE!")] // The numbers must be a row or a column
    [TestCase("CHOOSECOLS({1,2,3},1,A2:B3)", "#VALUE!")]
    [TestCase("CHOOSEROWS({1;2;3},{1,2;2,3})", "#VALUE!")]
    [TestCase("CHOOSECOLS(A2:C4,0)", "#VALUE!")]
    [TestCase("CHOOSECOLS(A2:C4,Z1)", "#VALUE!")]
    [TestCase("CHOOSECOLS(A2:C4,1,4)", "#VALUE!")]
    [TestCase("CHOOSECOLS(A2:C4,-4)", "#VALUE!")]
    [TestCase("CHOOSECOLS(A2:C4,{1,#NUM!})", "#NUM!")]
    [TestCase("CHOOSECOLS(A2:C4,1,NA())", "#N/A")]
    [TestCase("CHOOSECOLS(NA(),1)", "#N/A")]
    [TestCase("CHOOSECOLS(A1:C1048576,SEQUENCE(17,1,1,0))", "#NUM!")]
    // CHOOSEROWS
    [TestCase("CHOOSEROWS(A2:B4,1,3,1)", "1,2;7,8;1,2")]
    [TestCase("CHOOSEROWS(A2:B4,{1,3},2,1)", "1,2;7,8;4,5;1,2")]
    [TestCase("CHOOSEROWS(A2:B4,-1,-2)", "7,8;4,5")]
    [TestCase("CHOOSEROWS(A2:B4,4)", "#VALUE!")]
    // HSTACK
    [TestCase("HSTACK(A2:B3,E2:F3)", "1,2,Ben,Peter;4,5,John,Hillary")]
    [TestCase("HSTACK(A2:B4,E2:F3,J2:K2)", "1,2,Ben,Peter,A,B;4,5,John,Hillary,#N/A,#N/A;7,8,#N/A,#N/A,#N/A,#N/A")]
    [TestCase("HSTACK(1,,\"a\",Z1)", "1,0,a,0")]
    [TestCase("HSTACK(1,NA(),2)", "1,#N/A,2")]
    [TestCase("HSTACK((A2,B3),2)", "#VALUE!,2")]
    [TestCase("IFERROR(HSTACK({1;2},3),\"x\")", "1,3;2,x")]
    [TestCase("COLUMNS(HSTACK(A1:P1048576,Q1))", "#NUM!")]
    [TestCase("COLUMNS(HSTACK(A1:XFD1,A1))", "#NUM!")]
    // VSTACK
    [TestCase("VSTACK(A2:B3,E2:F3)", "1,2;4,5;Ben,Peter;John,Hillary")]
    [TestCase("VSTACK(A2:B4,E2:G3,J2)", "1,2,#N/A;4,5,#N/A;7,8,#N/A;Ben,Peter,Mary;John,Hillary,Jenny;A,#N/A,#N/A")]
    [TestCase("VSTACK(5)", "5")]
    [TestCase("VSTACK(A:A,1)", "#NUM!")]
    // TOROW
    [TestCase("TOROW(E2:H4)", "Ben,Peter,Mary,Sam,John,Hillary,Jenny,James,Agnes,Harry,0,0")]
    [TestCase("TOROW(E2:H4,1)", "Ben,Peter,Mary,Sam,John,Hillary,Jenny,James,Agnes,Harry")]
    [TestCase("TOROW(E2:H4,1,TRUE)", "Ben,John,Agnes,Peter,Hillary,Harry,Mary,Jenny,Sam,James")]
    [TestCase("TOROW({1,2;3,4},,TRUE)", "1,3,2,4")]
    [TestCase("TOROW({1,#N/A;#REF!,4},2)", "1,4")]
    [TestCase("TOROW({1,#N/A;#REF!,4},1)", "1,#N/A,#REF!,4")]
    [TestCase("TOROW(IF({1,1,1},Z1:AB1,0),2)", "0,0,0")]
    [TestCase("TOROW(HSTACK(\"\",Z1,1),1)", ",1")] // An empty text is not a blank value
    [TestCase("TOROW(5)", "5")]
    [TestCase("TOROW(A1:A16385)", "#NUM!")]
    [TestCase("TOROW(A1:A16385,2)", "#NUM!")]
    [TestCase("TOROW(A2:C4,4)", "#VALUE!")]
    [TestCase("TOROW(A2:C4,-1)", "#VALUE!")]
    [TestCase("TOROW(A2:C4,NA())", "#N/A")]
    [TestCase("TOROW(A2:C4,,\"a\")", "#VALUE!")]
    // TOCOL
    [TestCase("TOCOL(A2:B3)", "1;2;4;5")]
    [TestCase("TOCOL(A2:B3,0,TRUE)", "1;4;2;5")]
    [TestCase("TOCOL(A:C,1)", "1;2;3;4;5;6;7;8;9")]
    [TestCase("TOCOL(CHOOSECOLS(A:C,3,1),3)", "3;1;6;4;9;7")]
    [TestCase("TOCOL(DROP(CHOOSECOLS(A:C,3,1),2,1),3)", "4;7")]
    [TestCase("SUM(TOCOL(SEQUENCE(40),1))", "820")]
    [TestCase("TOCOL(Z1:Z3,1)", "#CALC!")]
    [TestCase("TOCOL(Z1,1)", "#CALC!")]
    [TestCase("TOCOL(NA(),2)", "#CALC!")]
    [TestCase("TOCOL(NA())", "#N/A")]
    [TestCase("ROWS(TOCOL(A:A))", "1048576")]
    [TestCase("ROWS(TOCOL(A:B))", "#NUM!")]
    // WRAPROWS
    [TestCase("WRAPROWS(J2:P2,3)", "A,B,C;D,E,F;G,#N/A,#N/A")]
    [TestCase("WRAPROWS(J2:P2,3,\"x\")", "A,B,C;D,E,F;G,x,x")]
    [TestCase("WRAPROWS({1;2;3;4},2)", "1,2;3,4")]
    [TestCase("WRAPROWS({1;2;3},9)", "1,2,3")]
    [TestCase("WRAPROWS({1,2,3},2,)", "1,2;3,#N/A")]
    [TestCase("WRAPROWS({1,2,3},2,Z1)", "1,2;3,0")]
    [TestCase("WRAPROWS({1,2,3},2,#REF!)", "1,2;3,#REF!")]
    [TestCase("WRAPROWS(5,2)", "5")]
    [TestCase("WRAPROWS(A2:B3,2)", "#VALUE!")]
    [TestCase("WRAPROWS(J2:P2,0)", "#NUM!")]
    [TestCase("WRAPROWS(J2:P2,)", "#NUM!")]
    [TestCase("WRAPROWS(J2:P2,-1)", "#NUM!")]
    [TestCase("WRAPROWS(J2:P2,\"a\")", "#VALUE!")]
    [TestCase("WRAPROWS(NA(),2)", "#N/A")]
    [TestCase("WRAPROWS(A1:A20000,20000)", "#NUM!")]
    // WRAPCOLS
    [TestCase("WRAPCOLS(J2:O2,3)", "A,D;B,E;C,F")]
    [TestCase("WRAPCOLS(J2:P2,3,\"x\")", "A,D,G;B,E,x;C,F,x")]
    [TestCase("WRAPCOLS(J2:P2,9)", "A;B;C;D;E;F;G")]
    [TestCase("WRAPCOLS(A1:A20000,1)", "#NUM!")]
    // EXPAND
    [TestCase("EXPAND(A2:B3,3,3)", "1,2,#N/A;4,5,#N/A;#N/A,#N/A,#N/A")]
    [TestCase("EXPAND(A2,3,3,\"-\")", "1,-,-;-,-,-;-,-,-")]
    [TestCase("EXPAND(A2:B3,,3,0)", "1,2,0;4,5,0")]
    [TestCase("EXPAND(A2:B3,3)", "1,2;4,5;#N/A,#N/A")]
    [TestCase("EXPAND(A2:B3,Z1,3,Z1)", "1,2,0;4,5,0")]
    [TestCase("EXPAND(A2:B3,2,2)", "1,2;4,5")]
    [TestCase("EXPAND(A2:B3,1)", "#VALUE!")]
    [TestCase("EXPAND(A2:B3,2,1)", "#VALUE!")]
    [TestCase("EXPAND(A2:B3,\"a\")", "#VALUE!")]
    [TestCase("EXPAND(A2:B3,NA())", "#N/A")]
    [TestCase("EXPAND(#REF!,2)", "#REF!")]
    [TestCase("ROWS(EXPAND(1,1048577))", "#NUM!")]
    [TestCase("ROWS(EXPAND(1,1,16385))", "#NUM!")]
    [TestCase("ROWS(EXPAND(1,1048576,17))", "#NUM!")]
    // Other formulas with the results
    [TestCase("TAKE(SORT(VSTACK(A2:A4,{5;3}),,-1),2)", "7;5")]
    [TestCase("SUM(DROP(A2:A4,1):A2)", "12")]
    [TestCase("ROW(TAKE(A2:C4,-1))", "4")]
    [TestCase("COUNTIF(DROP(A2:C4,1),\">5\")", "4")]
    [TestCase("ROW(TAKE({1;2},1))", "#VALUE!")]
    [TestCase("LET(x,TAKE(A2:C4,1),COLUMNS(x))", "3")]
    [TestCase("MATCH(6,CHOOSECOLS(A:C,3),0)", "3")]
    [TestCase("MATCH(7,DROP(CHOOSEROWS(A1:C5,1,2,3,4,5),1,0),0)", "#N/A")]
    public void Function_gives_array(string formula, string expected)
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);
        ws.Cell("R6").SetDynamicFormulaA1(formula);

        Assert.AreEqual(expected, GetSpill(ws.Cell("R6")));
    }

    // An array can't have a lambda, but a result with only the lambda keeps it.
    [TestCase("TAKE(LAMBDA(x,x+1),1)(2)", 3)]
    [TestCase("LET(f,CHOOSECOLS(LAMBDA(x,x+1),1),f(2))", 3)]
    [TestCase("LET(f,HSTACK(LAMBDA(x,x+1)),f(2))", 3)]
    [TestCase("LET(f,TOCOL(LAMBDA(x,x+1),2),f(2))", 3)]
    [TestCase("LET(f,WRAPROWS(LAMBDA(x,x+1),1),f(2))", 3)]
    [TestCase("LET(f,EXPAND(LAMBDA(x,x+1),1),f(2))", 3)]
    [TestCase("INDEX(VSTACK(1,LAMBDA(x,x)),2)", XLError.Calculation)]
    [TestCase("INDEX(EXPAND(LAMBDA(x,x),2),1)", XLError.Calculation)]
    public void Lambda_is_a_value(string formula, object expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").SetDynamicFormulaA1(formula);
        Assert.AreEqual(XLCellValue.FromObject(expected), ws.Cell("A1").Value);
    }

    [TestCase("VSTACK('S1:S3'!A1:B1)", "1,0;2,0;3,0")]
    [TestCase("HSTACK('S1:S3'!A1:A2,9)", "1,2,3,9;0,0,0,#N/A")]
    [TestCase("TOCOL('S1:S3'!A1:B1,1)", "1;2;3")]
    [TestCase("TOROW('S1:S3'!A1:B1,,TRUE)", "1,0,2,0,3,0")]
    [TestCase("TAKE('S1:S3'!A1:B1,1)", "#VALUE!")]
    [TestCase("HSTACK((B5,Result!C6),9)", "#VALUE!,9")]
    [TestCase("HSTACK((B5,'S1'!C6),9)", "#VALUE!,9")]
    [TestCase("HSTACK(('S1'!A1,'S2'!A1),9)", "#VALUE!,9")]
    [TestCase("HSTACK('S1:S1'!A1:B1,9)", "1,0,9")]
    public void Function_accepts_reference_to_many_sheets(string formula, string expected)
    {
        using var wb = new XLWorkbook();
        for (var i = 1; i <= 3; ++i)
            wb.AddWorksheet($"S{i}").Cell("A1").Value = i;

        var cell = wb.AddWorksheet("Result").Cell("A1").SetDynamicFormulaA1(formula);
        Assert.AreEqual(expected, GetSpill(cell));

        if (expected.Contains("2", StringComparison.Ordinal))
        {
            wb.Worksheet("S2").Cell("A1").Value = 7;
            Assert.AreEqual(expected.Replace("2", "7", StringComparison.Ordinal), GetSpill(cell));
        }
    }

    [Test]
    public void Legacy_formula_uses_one_value()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);

        // The result is an array, so the formula uses its first value.
        ws.Cell("R9").FormulaA1 = "CHOOSECOLS(A2:C4,2)";
        ws.Cell("S9").FormulaA1 = "SUM(HSTACK(A2:A4*2,B2:B4))";
        Assert.AreEqual(2, ws.Cell("R9").Value);
        Assert.AreEqual(39, ws.Cell("S9").Value);
        Assert.IsTrue(ws.Cell("R10").IsEmpty());

        // The result is a reference, so the formula uses the implicit intersection.
        ws.Cell("R3").FormulaA1 = "TAKE(A2:C4,,1)";
        ws.Cell("S9").FormulaA1 = "DROP(A2:C4,,2)";
        Assert.AreEqual(4, ws.Cell("R3").Value);
        Assert.AreEqual(XLError.IncompatibleValue, ws.Cell("S9").Value);
    }

    [Test]
    public void Array_formula_uses_result()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);
        ws.Range("R1:S3").FormulaArrayA1 = "TAKE(A2:C4,2,2)";
        Assert.AreEqual(5, ws.Cell("S2").Value);
        Assert.AreEqual(XLError.NoValueAvailable, ws.Cell("R3").Value);
    }

    [Test]
    public void Spill_changes_with_source()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);
        ws.Cell("R1").SetDynamicFormulaA1("VSTACK(TAKE(A2:C4,Z1),DROP(A2:C4,Z2))");
        ws.Cell("W1").FormulaA1 = "SUM(TAKE(A2:A4,1):A3)";
        ws.Cell("Z1").Value = 1;
        ws.Cell("Z2").Value = 2;
        Assert.AreEqual("1,2,3;7,8,9", GetSpill(ws.Cell("R1")));
        Assert.AreEqual(5, ws.Cell("W1").Value);

        ws.Cell("Z2").Value = 1;
        ws.Cell("A2").Value = 10;
        Assert.AreEqual("10,2,3;4,5,6;7,8,9", GetSpill(ws.Cell("R1")));
        Assert.AreEqual(14, ws.Cell("W1").Value);

        ws.Row(3).InsertRowsAbove(1);
        ws.Cell("B3").Value = 20;
        Assert.AreEqual("10,2,3;0,20,0;4,5,6;7,8,9", GetSpill(ws.Cell("R1")));
    }

    [Test]
    public void Saved_formula_has_prefixes_and_loads()
    {
        using var stream = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = CreateSheet(wb);
            ws.Cell("R1").SetDynamicFormulaA1("IFNA(HSTACK(TAKE(A2:C4,1),XOR(TRUE)),SWITCH(1,2,3,4))");
            Assert.AreEqual("_xlfn.IFNA(_xlfn.HSTACK(_xlfn.TAKE(A2:C4,1),_xlfn.XOR(TRUE)),_xlfn.SWITCH(1,2,3,4))", ws.Cell("R1").FormulaA1);
            wb.SaveAs(stream, validate: true, evaluateFormulae: true);
        }

        using var loaded = new XLWorkbook(stream);
        loaded.RecalculateAllFormulas();
        Assert.AreEqual("1,2,3,TRUE", GetSpill(loaded.Worksheet(1).Cell("R1")));
    }

    [Test]
    public void Array_of_many_nested_functions_needs_little_stack()
    {
        // Each function gives a view of its array. A stack overflow stops the process. The names make 24 000 views with
        // few calls in each other, so the calls do not use the stack.
        var shape = "a";
        for (var i = 0; i < 20; ++i)
            shape = $"DROP(VSTACK(TRANSPOSE({shape}),0),-1)";

        XLCellValue result = Blank.Value;
        var thread = new Thread(() =>
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            wb.DefinedNames.Add("Shape", $"LAMBDA(a,{shape})");
            wb.DefinedNames.Add("Shapes", $"LAMBDA(a,{Repeat("Shape")})");
            result = ws.Evaluate($"SUM({Repeat("Shapes").Replace("(a)", "({1;2})", StringComparison.Ordinal)})");
        }, 1024 * 1024);
        thread.Start();
        thread.Join();
        Assert.AreEqual(3, result);

        static string Repeat(string name) => string.Concat(Enumerable.Repeat(name + "(", 20)) + "a" + new string(')', 20);
    }

    private static IXLWorksheet CreateSheet(XLWorkbook wb)
    {
        var ws = wb.AddWorksheet();
        ws.Cell("A2").InsertData(Enumerable.Range(0, 3).Select(x => new[] { 3 * x + 1, 3 * x + 2, 3 * x + 3 }));
        ws.Cell("E2").InsertData(new[]
        {
            new[] { "Ben", "Peter", "Mary", "Sam" },
            new[] { "John", "Hillary", "Jenny", "James" },
            new[] { "Agnes", "Harry" },
        });
        ws.Cell("J2").InsertData(new[] { new[] { "A", "B", "C", "D", "E", "F", "G" } });
        return ws;
    }

    private static string GetSpill(IXLCell cell)
    {
        _ = cell.Value;
        var range = cell.Worksheet.Range(cell.FormulaReference!);
        return string.Join(";", range.Rows().Select(row => string.Join(",", row.Cells().Select(x => x.GetString()))));
    }
}
