using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

/// <summary>
/// Recorded results of Excel 16 for Windows that were different in ClosedXML, and similar formulas. A comment marks each result that is not recorded.
/// </summary>
[TestFixture]
public class WindowsResultTests
{
    [TestCase("AMORLINC(1000,45,60,0,0,0.1,1)", 4.10958904109589)] // The day 60 is 1900-02-29
    [TestCase("INFO(\"release\")", "16.0")]
    [TestCase("IFERROR(Z1,1)&\"|\"", "|")]
    [TestCase("IFS(TRUE,Z1)&\"|\"", "|")]
    [TestCase("IFS(TRUE,IFERROR(Z1,1))&\"|\"", "0|")]
    [TestCase("SWITCH(1,1,Z1)&\"|\"", "|")]
    [TestCase("IMPRODUCT(G1:G3)", "0")] // The cell G2 is blank
    [TestCase("IMPRODUCT(G1,G1:G3)", XLError.IncompatibleValue)] // Not recorded: the product is too large before the blank cell
    public void Function_gives_the_result_of_Excel(string formula, object expected)
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);
        ws.Cell("J1").FormulaA1 = formula;

        if (expected is double number)
            Assert.AreEqual(number, ws.Cell("J1").Value.GetNumber(), 1E-14);
        else
            Assert.AreEqual(XLCellValue.FromObject(expected), ws.Cell("J1").Value);
    }

    [TestCase("VALUE(\"5\"&CHAR(10))")]
    [TestCase("(\"1/2/2020\"&CHAR(10))*1")]
    [TestCase("(CHAR(9)&\"5\")*1")]
    [TestCase("(\"1:30\"&CHAR(13))*1")]
    [TestCase("(\"1/2/2020\"&CHAR(9)&\"1:30:00\")*1")] // Not recorded
    [TestCase("VALUE(\"1/2/2020\"&CHAR(10))")]
    [TestCase("VALUE(\"1:30\"&CHAR(10))")]
    [TestCase("VALUE(\"January 2020\"&CHAR(10))")]
    [TestCase("DATEVALUE(CHAR(9)&\"1/2/2020\")")]
    [TestCase("TIMEVALUE(\"1:30\"&CHAR(10))")]
    public void Text_with_a_tab_or_an_end_of_a_line_is_not_a_number_or_a_date(string formula)
    {
        Assert.AreEqual(XLError.IncompatibleValue, XLWorkbook.EvaluateExpr(formula));
    }

    [Test]
    public void Blank_item_of_an_array_is_zero_in_ifs()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);
        ws.Cell("H1").FormulaA1 = "CONCAT(IFS({TRUE;TRUE},Z1:Z2)&\"|\")";
        ws.Cell("H2").FormulaA1 = "COUNT(IFS({TRUE;TRUE},Z1:Z2))";
        ws.Cell("H3").FormulaA1 = "CONCAT(IFS({TRUE;TRUE},IFERROR(Z1,1))&\"|\")";
        Assert.AreEqual("0|0|", ws.Cell("H1").Value);
        Assert.AreEqual(2, ws.Cell("H2").Value);
        Assert.AreEqual("0|0|", ws.Cell("H3").Value);

        // The result of IFS(TRUE,) is not recorded.
        ws.Range("J1:J2").FormulaArrayA1 = "IFS({TRUE;TRUE},Z1:Z2)&\"|\"";
        Assert.AreEqual("0|", ws.Cell("J1").Value);
        Assert.AreEqual("0|", ws.Cell("J2").Value);
        Assert.AreEqual("0|", ws.Evaluate("IFS(TRUE,)&\"|\""));
        Assert.AreEqual(XLError.NoValueAvailable, ws.Evaluate("IFS(Z1,1)"));
        Assert.AreEqual(XLError.NoValueAvailable, ws.Evaluate("IFS(IFERROR(Z1,1),1)"));
    }

    [Test]
    public void Normal_formula_uses_only_the_first_column_number_of_a_lookup()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);
        ws.Cell("J1").FormulaA1 = "VLOOKUP(2,A1:C3,{1,#NUM!})";
        ws.Range("J2:K2").FormulaArrayA1 = "VLOOKUP(2,A1:C3,{1,#NUM!})";

        Assert.AreEqual(2, ws.Cell("J1").Value);
        Assert.AreEqual(XLError.CellReference, ws.Cell("J2").Value);
        Assert.AreEqual(XLError.CellReference, ws.Cell("K2").Value);

        ws.Cell("J3").FormulaA1 = "HLOOKUP(1,A1:C3,{2;9})";
        ws.Cell("J4").FormulaA1 = "SUM(VLOOKUP(2,A1:C3,{2,9}))";
        Assert.AreEqual(2, ws.Cell("J3").Value);
        Assert.AreEqual(20, ws.Cell("J4").Value);

        ws.Cell("J5").FormulaA1 = "SUM(VLOOKUP(2,A1:C3,{1,2}))";
        ws.Cell("J6").FormulaA1 = "SUMPRODUCT(VLOOKUP(2,A1:C3,{1,2}))";
        ws.Cell("J7").SetDynamicFormulaA1("SUM(VLOOKUP(2,A1:C3,{1,2}))");
        ws.Cell("J8").FormulaA1 = "SUM(VLOOKUP({1;2},A1:C3,{2,9}))";
        ws.Cell("J9").FormulaA1 = "SUM(HLOOKUP({1;10},A1:C3,{2;9}))";
        ws.Cell("J10").FormulaA1 = "LAMBDA(x,SUM(VLOOKUP(x,A1:C3,{1,2})))(2)";
        ws.Cell("J11").FormulaA1 = "COLUMNS(VLOOKUP(2,A1:C3,{1,2}))";
        ws.Cell("J12").FormulaA1 = "SUM(VLOOKUP({1;2},A1:C3,{2}))"; // Recorded with different cells
        ws.Cell("J13").FormulaA1 = "BYROW(A1:B3,TRANSPOSE)"; // The recorded result is #VALUE!. Excel also saves #CALC! as #VALUE!.
        Assert.AreEqual(2, ws.Cell("J5").Value);
        Assert.AreEqual(22, ws.Cell("J6").Value);
        Assert.AreEqual(22, ws.Cell("J7").Value);
        Assert.AreEqual(10, ws.Cell("J8").Value);
        Assert.AreEqual(2, ws.Cell("J9").Value);
        Assert.AreEqual(2, ws.Cell("J10").Value);
        Assert.AreEqual(2, ws.Cell("J11").Value);
        Assert.AreEqual(10, ws.Cell("J12").Value);
        Assert.AreEqual(XLError.Calculation, ws.Cell("J13").Value);
    }

    [Test]
    public void Lookup_without_a_match_does_not_read_the_column_number()
    {
        // The cell of the number depends on the formula, so a read of the cell is a cycle.
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);
        ws.Cell("J1").FormulaA1 = "IFERROR(VLOOKUP(\"none\",A1:C3,K1,FALSE),0)";
        ws.Cell("K1").FormulaA1 = "J1+1";
        Assert.AreEqual(0, ws.Cell("J1").Value);
        Assert.AreEqual(1, ws.Cell("K1").Value);
    }

    [Test]
    public void Spill_range_of_a_normal_formula_is_its_cell()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);
        ws.Cell("E1").FormulaA1 = "=1+0";
        ws.Cell("J1").FormulaA1 = "SUM(E1#)";
        Assert.AreEqual(1, ws.Cell("J1").Value);

        // The result after a change of the formula is not recorded.
        ws.Cell("E1").FormulaA1 = "=1+1";
        Assert.AreEqual(2, ws.Cell("J1").Value);

        ws.Cell("E1").Value = 5;
        Assert.AreEqual(XLError.CellReference, ws.Cell("J1").Value);
    }

    [Test]
    public void Spill_range_of_an_array_formula_is_its_range()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);
        ws.Cell("J1").FormulaA1 = "SUM(E1#)";
        ws.Range("E1:E2").FormulaArrayA1 = "A1:A2";
        ws.Cell("J2").FormulaA1 = "SUM(E2#)";
        Assert.AreEqual(3, ws.Cell("J1").Value);
        Assert.AreEqual(XLError.CellReference, ws.Cell("J2").Value);

        // The result after a change of the array is not recorded.
        ws.Cell("A2").Value = 5;
        Assert.AreEqual(6, ws.Cell("J1").Value);
    }

    [TestCase("COUNT((Jan:Mar!A1:B2))", 0)]
    [TestCase("AREAS((Jan:Mar!A1))", XLError.NameNotRecognized)]
    [TestCase("SUM(Jan:Mar!A1)", 6)] // Recorded in a different workbook
    [TestCase("SUM((Jan:Mar!A1))", XLError.NameNotRecognized)]
    [TestCase("SUM((Jan:Jan!A1))", 1)] // Not recorded: Excel changes the reference to Jan!A1
    [Issue("366")]
    public void Range_of_sheets_in_parentheses_is_not_a_reference(string formula, object expected)
    {
        using var wb = new XLWorkbook();
        var number = 0;
        foreach (var name in new[] { "Jan", "Feb", "Mar" })
            wb.AddWorksheet(name).Cell("A1").Value = ++number;

        Assert.AreEqual(XLCellValue.FromObject(expected), wb.AddWorksheet().Evaluate(formula));
    }

    /// <summary>
    /// The columns A to C have the numbers from 1 with the factors 1, 10 and 100.
    /// </summary>
    private static IXLWorksheet CreateSheet(XLWorkbook wb)
    {
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new[] { (1, 10, 100), (2, 20, 200), (3, 30, 300) });
        ws.Cell("G1").Value = 1E300;
        ws.Cell("G3").Value = 1E300;
        return ws;
    }
}
