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
    [TestCase("(\"1:30\"&CHAR(13))*1")] // Not recorded
    [TestCase("(\"1/2/2020\"&CHAR(9)&\"1:30:00\")*1")] // Not recorded
    [TestCase("VALUE(\"1/2/2020\"&CHAR(10))")] // Not recorded
    [TestCase("VALUE(\"January 2020\"&CHAR(10))")] // Not recorded
    [TestCase("DATEVALUE(CHAR(9)&\"1/2/2020\")")] // Not recorded
    [TestCase("TIMEVALUE(\"1:30\"&CHAR(10))")] // Not recorded
    public void Text_with_a_tab_or_an_end_of_a_line_is_not_a_number_or_a_date(string formula)
    {
        Assert.AreEqual(XLError.IncompatibleValue, XLWorkbook.EvaluateExpr(formula));
    }

    [Test]
    public void Blank_cell_of_a_range_stays_blank_in_an_array_formula()
    {
        // These results are not recorded. The recorded result with one blank cell is also an empty text.
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);
        ws.Range("J1:J2").FormulaArrayA1 = "IFS({TRUE;TRUE},Z1:Z2)&\"|\"";
        Assert.AreEqual("|", ws.Cell("J1").Value);
        Assert.AreEqual("|", ws.Cell("J2").Value);
        Assert.AreEqual("|", ws.Evaluate("IFS({TRUE;TRUE},IFERROR(Z1,1))&\"|\""));
        Assert.AreEqual(0, ws.Evaluate("COUNT(IFS({TRUE;TRUE},Z1:Z2))"));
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

        // These results are not recorded.
        ws.Cell("J3").FormulaA1 = "HLOOKUP(1,A1:C3,{2;9})";
        ws.Cell("J4").FormulaA1 = "SUM(VLOOKUP(2,A1:C3,{1,9}))";
        Assert.AreEqual(2, ws.Cell("J3").Value);
        Assert.AreEqual(XLError.CellReference, ws.Cell("J4").Value);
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

        // The results for a constant and for an array formula are not recorded.
        ws.Cell("E1").Value = 5;
        Assert.AreEqual(XLError.CellReference, ws.Cell("J1").Value);
        ws.Range("E1:E2").FormulaArrayA1 = "A1:A2";
        Assert.AreEqual(XLError.CellReference, ws.Cell("J1").Value);
    }

    [TestCase("COUNT((Jan:Mar!A1:B2))", 0)]
    [TestCase("AREAS((Jan:Mar!A1))", XLError.NameNotRecognized)]
    [TestCase("SUM(Jan:Mar!A1)", 6)] // Not recorded in the same workbook
    [TestCase("SUM((Jan:Mar!A1))", XLError.NameNotRecognized)] // Not recorded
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
