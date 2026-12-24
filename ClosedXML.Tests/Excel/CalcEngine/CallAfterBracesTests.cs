using System.IO;
using ClosedXML.Excel;
using ClosedXML.Excel.CalcEngine;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

/// <summary>
/// Tests for a call after an expression in braces and for functions that are operands of a reference operator. Excel accepts
/// these formulas.
/// </summary>
[TestFixture]
internal class CallAfterBracesTests
{
    [TestCase("(LAMBDA(x,x+1))(5)", 6)]
    [TestCase("((LAMBDA(x,x+1)))(5)*2", 12)]
    [TestCase("(LAMBDA(a,LAMBDA(b,a-b)))(5)(3)", 2)]
    [TestCase("(LAMBDA(a,LAMBDA(b,a-b))(5))(3)", 2)]
    [TestCase("(IF(TRUE,LAMBDA(x,x+1),LAMBDA(x,x-1)))(1)", 2)]
    [TestCase("LET(f,LAMBDA(x,x+A1),(f)(5))", 6)]
    [TestCase("(AddFirst)(5)", 6)]
    [TestCase("SUM(LET(x,A1,x):A3)", 6)]
    [TestCase("SUM(A3:LAMBDA(x,x)(A2))", 5)]
    public void Formula_has_result(string formula, double expected)
    {
        using var wb = CreateWorkbook(out var ws);
        Assert.AreEqual(expected, ws.Evaluate(formula));

        ws.Cell("C1").FormulaA1 = formula;
        ws.Cell("C3").SetDynamicFormulaA1(formula);
        ws.Range("C5:C5").FormulaArrayA1 = formula;
        Assert.AreEqual(expected, ws.Cell("C1").Value);
        Assert.AreEqual(expected, ws.Cell("C3").Value);
        Assert.AreEqual(expected, ws.Cell("C5").Value);
    }

    [TestCase("(A1)(5)", XLError.CellReference)]
    [TestCase("(FirstCell)(5)", XLError.CellReference)]
    [TestCase("LET(x,A1,x(5))", XLError.CellReference)]
    [TestCase("LET(x,A1+1,x(5))", XLError.IncompatibleValue)]
    [TestCase("(LAMBDA(x,x+1))(1,2)", XLError.IncompatibleValue)]
    [TestCase("(Unknown)(5)", XLError.NameNotRecognized)]
    [TestCase("SUM(TAKE(A1:A3,1):A2)", XLError.NameNotRecognized)]
    [TestCase("SUM(IFS(TRUE,A1):A2)", XLError.NameNotRecognized)]
    public void Formula_with_an_incorrect_operand_is_an_error(string formula, XLError expected)
    {
        using var wb = CreateWorkbook(out var ws);
        ws.Cell("C1").FormulaA1 = formula;
        ws.Cell("C2").FormulaA1 = "A1+A2";

        wb.RecalculateAllFormulas();

        Assert.AreEqual(expected, ws.Cell("C1").Value);
        Assert.AreEqual(3, ws.Cell("C2").Value);
    }

    [TestCase("(1+2)(5)")]
    [TestCase("IFERROR(LAMBDA(x,x),1)(5)")]
    public void Call_after_a_value_is_a_parse_error(string formula)
    {
        // Excel refuses the first formula and removes the second one from a file.
        Assert.Throws<ExpressionParseException>(() => XLWorkbook.EvaluateExpr(formula));
    }

    [TestCase("LET(f,LAMBDA(x,x+A1),(f)(5))", 15)]
    [TestCase("(AddFirst)(5)", 15)]
    [TestCase("(LAMBDA(x,x+A1))(5)", 15)]
    [TestCase("SUM(LET(x,A1,x):A3)", 15)]
    public void Change_of_a_cell_calculates_the_formula_again(string formula, double expected)
    {
        using var wb = CreateWorkbook(out var ws);
        ws.Cell("C1").FormulaA1 = formula;
        _ = ws.Cell("C1").Value;

        ws.Cell("A1").Value = 10;

        Assert.AreEqual(expected, ws.Cell("C1").Value);
    }

    [Test]
    public void Save_and_load_keep_the_formula()
    {
        const string formula = "LET(f,LAMBDA(x,x+A1),(f)(5))+(LAMBDA(x,x))(1)";
        using var ms = new MemoryStream();
        using (var wb = CreateWorkbook(out var ws))
        {
            ws.Cell("C1").FormulaA1 = formula;
            ws.Row(1).InsertRowsAbove(1);
            wb.SaveAs(ms, validate: true);
        }

        using var loaded = new XLWorkbook(ms);
        var cell = loaded.Worksheet(1).Cell("C2");
        Assert.AreEqual("_xlfn.LET(_xlpm.f,_xlfn.LAMBDA(_xlpm.x,_xlpm.x+A2),(_xlpm.f)(5))+(_xlfn.LAMBDA(_xlpm.x,_xlpm.x))(1)", cell.FormulaA1);
        loaded.RecalculateAllFormulas();
        Assert.AreEqual(7, cell.Value);
    }

    private static XLWorkbook CreateWorkbook(out IXLWorksheet ws)
    {
        var wb = new XLWorkbook();
        ws = wb.AddWorksheet("S");
        ws.Cell("A1").InsertData(new[] { 1, 2, 3 });
        wb.DefinedNames.Add("AddFirst", "LAMBDA(x,x+S!$A$1)");
        wb.DefinedNames.Add("FirstCell", "S!$A$1");
        return wb;
    }
}
