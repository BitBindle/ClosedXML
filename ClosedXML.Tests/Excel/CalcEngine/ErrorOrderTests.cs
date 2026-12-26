using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

/// <summary>
/// Tests for the error that a function returns if more than one argument has an error, or if a function does not accept an
/// argument with an error or with a reference to more than one sheet. The expected values are recorded results of Excel for
/// equal or similar arguments. The error value as an argument of WORKDAY.INTL and IRR has no recorded result.
/// </summary>
[TestFixture]
public class ErrorOrderTests
{
    // The cells H1 and H2 have the errors #DIV/0! and #NUM!. The cell B1 has the error #N/A.
    [TestCase("DELTA(\"x\",1/0)", "#DIV/0!")]
    [TestCase("GESTEP(\"x\",1/0)", "#DIV/0!")]
    [TestCase("DAYS(\"x\",1/0)", "#DIV/0!")]
    [TestCase("WEEKDAY(-1,\"abc\")", "#VALUE!")]
    [TestCase("VLOOKUP(H1,1,H2)", "#DIV/0!")]
    [TestCase("HLOOKUP(H1,1,H2)", "#DIV/0!")]
    [TestCase("VLOOKUP(2,B1,2,FALSE)", "#N/A")]
    [TestCase("UNIQUE(H1,H2)", "#DIV/0!")]
    [TestCase("SORT(H1,H2)", "#DIV/0!")]
    [TestCase("TEXTJOIN(H1,H2,1)", "#NUM!")]
    [TestCase("T.TEST(1,H1,H2,1)", "#DIV/0!")]
    [TestCase("EXPAND(B1,5,2,0)", "#N/A")]
    [Issue("334")]
    public void Function_with_two_errors_gives_the_error_of_Excel(string formula, string expected)
    {
        AssertResult(formula, expected);
    }

    [TestCase("GROWTH({2;4;8;16},{1;2;3;4},B1,FALSE)", "#VALUE!")]
    [TestCase("TREND({2;4;6},B1,,FALSE)", "#REF!")]
    [TestCase("PERCENTOF(2,{1,#DIV/0!,3})", "#NUM!")]
    [TestCase("DMAX(D1:E4,H1,D1:D2)", "#VALUE!")]
    [TestCase("WORKDAY.INTL(DATE(2024,1,15),5,B1)", "#NUM!")]
    [TestCase("WORKDAY.INTL(DATE(2024,1,15),5,#N/A)", "#N/A")]
    [TestCase("IRR(B1,0.15)", "#VALUE!")]
    [TestCase("IRR(#N/A,0.15)", "#N/A")]
    [Issue("334")]
    public void Error_of_an_argument_becomes_the_error_of_Excel(string formula, string expected)
    {
        AssertResult(formula, expected);
    }

    [TestCase("MULTINOMIAL((A1,A2))", "#VALUE!")]
    [TestCase("TEXTJOIN(\",\",TRUE,(A1,A2))", "#VALUE!")]
    [TestCase("COUNTIF(Sheet1:Sheet2!A1,1)", "#VALUE!")]
    [TestCase("ISREF(TwoSheets)", "FALSE")]
    [TestCase("SUM(TwoSheets)", "#VALUE!")]
    [TestCase("ISREF(Sheet1:Sheet2!A1)", "FALSE")]
    [TestCase("ROWS(Sheet1:Sheet2!A1)", "#VALUE!")]
    [TestCase("COLUMNS(Sheet1:Sheet2!A1)", "#VALUE!")]
    [TestCase("INDEX(Sheet1:Sheet2!A1,1)", "#VALUE!")]
    [TestCase("IFS(TRUE,Sheet1:Sheet2!A1)", "#VALUE!")]
    [TestCase("SWITCH(1,1,Sheet1:Sheet2!A1)", "#VALUE!")]
    [TestCase("Sheet1:Sheet2!A1+1", "#REF!")]
    [TestCase("SHEETS(42)", "#N/A")]
    [Issue("334")]
    public void Function_refuses_a_union_or_a_reference_to_more_than_one_sheet(string formula, string expected)
    {
        AssertResult(formula, expected);
    }

    private static void AssertResult(string formula, string expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        wb.AddWorksheet("Sheet2").Cell("A1").Value = 1;
        wb.DefinedNames.Add("TwoSheets", "Sheet1!$A$1,Sheet2!$A$1");
        ws.Cell("A1").InsertData(new[] { 4, 8 });
        ws.Cell("B1").FormulaA1 = "NA()";
        ws.Cell("D1").InsertData(new object[] { ("k", "v"), ("a", 10), ("b", 20), ("a", 30) });
        ws.Cell("H1").FormulaA1 = "1/0";
        ws.Cell("H2").FormulaA1 = "SQRT(-1)";
        var cell = ws.Cell("J9");

        cell.FormulaA1 = formula;

        Assert.AreEqual(expected, cell.Value.ToString());
    }
}
