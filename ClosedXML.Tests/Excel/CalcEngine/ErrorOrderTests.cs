using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

/// <summary>
/// Tests for the error that a function returns. More than one argument can have an error. Or the function does not accept an
/// argument with an error or with a reference to more than one sheet. The expected values are recorded results of Excel for
/// equal or similar arguments. These arguments have no recorded result:
/// <list type="bullet">
/// <item>an error value of WORKDAY.INTL, IRR and MATCH, or as the row or column number of VLOOKUP and HLOOKUP</item>
/// <item>a text that is not a number</item>
/// <item>a range of sheets of ROW, and a union of SUMX2MY2</item>
/// </list>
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
    [TestCase("VLOOKUP(\"b\",D1:E4,1/0,NA())", "#DIV/0!")]
    [TestCase("UNIQUE(H1,H2)", "#DIV/0!")]
    [TestCase("RANDBETWEEN(H1,H2)", "#NUM!")]
    [TestCase("TEXT(H1,H2)", "#DIV/0!")]
    [TestCase("TTEST(1,H1,H2,1)", "#DIV/0!")]
    [TestCase("PIVOTBY(1,1,H1,H2)", "#DIV/0!")]
    [TestCase("SORTBY(B1,D1:D3,1)", "#N/A")]
    [TestCase("WRAPROWS(B1,2,0)", "#N/A")]
    [TestCase("WRAPCOLS(B1,2,0)", "#N/A")]
    [TestCase("GROUPBY(B1,1,SUM)", "#N/A")]
    [TestCase("ARRAYTOTEXT(\"hi\",B1)", "#N/A")]
    [TestCase("PROB(B1,D1:D3,2,4)", "#N/A")]
    [TestCase("SORT(H1,H2)", "#DIV/0!")]
    [TestCase("TEXTJOIN(H1,H2,1)", "#NUM!")]
    [TestCase("T.TEST(1,H1,H2,1)", "#DIV/0!")]
    [TestCase("EXPAND(B1,5,2,0)", "#N/A")]
    [TestCase("TRIMMEAN(1/0,\"x\")", "#DIV/0!")]
    [TestCase("TRIMMEAN(H1,H2)", "#NUM!")]
    [TestCase("NETWORKDAYS.INTL(DATE(2024,1,1),DATE(2024,1,12),B1,{45292,45293})", "#VALUE!")]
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
    [TestCase("MATCH(2,{1;2;3},B1)", "#REF!")]
    [TestCase("MATCH(#N/A,{1;2;3},H1)", "#N/A")]
    [TestCase("VLOOKUP(\"b\",D1:E4,B1,FALSE)", "#REF!")]
    [TestCase("SUMX2MY2({1;2;3},B1)", "#N/A")]
    [TestCase("SUMX2MY2({1;2;3},A1)", "#N/A")]
    [TestCase("XIRR(-2,39448)", "#N/A")]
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
    [TestCase("ROW(Sheet1:Sheet2!A1)", "#VALUE!")]
    [TestCase("SUMX2MY2((A1,A2),{1;2;3})", "#VALUE!")]
    [TestCase("VLOOKUP(4,(A1:A2,D1:D3),1,FALSE)", "#N/A")]
    [TestCase("HLOOKUP(4,(A1:A2,D1:D3),1,FALSE)", "#N/A")]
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

    [TestCase("VLOOKUP(2,{1,2;2,3;4,7},\"x\",FALSE)")]
    [TestCase("VLOOKUP(9,{1,2;2,3;4,7},\"x\",FALSE)")]
    [TestCase("HLOOKUP(2,{1,2;2,3;4,7},\"x\",FALSE)")]
    [TestCase("MATCH(2,{1;2;3},\"x\")")]
    [Issue("334")]
    public void Text_that_is_not_a_number_is_not_an_error_value(string formula)
    {
        AssertResult(formula, "#VALUE!");
    }

    // VLOOKUP often has the function MATCH as its column number. IFNA must find the error of MATCH.
    [TestCase("VLOOKUP(\"b\",D1:E4,MATCH(\"missing\",D1:E1,0),FALSE)", "#N/A")]
    [TestCase("VLOOKUP(\"b\",D1:E4,1/0,FALSE)", "#DIV/0!")]
    [TestCase("HLOOKUP(\"v\",D1:E4,MATCH(\"missing\",D1:D4,0),FALSE)", "#N/A")]
    [TestCase("HLOOKUP(\"v\",D1:E4,1/0,FALSE)", "#DIV/0!")]
    [TestCase("HLOOKUP(\"v\",D1:E4,H1,FALSE)", "#REF!")]
    [TestCase("MATCH(2,{1;2;3},1/0)", "#DIV/0!")]
    [Issue("334")]
    public void Error_value_of_a_function_stays_the_result(string formula, string expected)
    {
        AssertResult(formula, expected);
    }

    [Test]
    [Issue("334")]
    public void Internal_rate_of_return_accepts_a_reference_to_more_than_one_area()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("S1");
        wb.AddWorksheet("S2").Cell("A1").Value = 121;
        ws.Cell("A1").Value = -100;
        ws.Cell("C2").Value = 121;

        Assert.AreEqual(0.1, (double)ws.Evaluate("IRR((A1,C1:C2,C2))-IRR({-100;121;121})+0.1"), 1e-9);
        Assert.AreEqual(0.21, (double)ws.Evaluate("IRR('S1:S2'!A1)"), 1e-9);
    }

    /// <summary>
    /// Excel reads the single values before the values of arrays and references. The cells L1 and L2 have a number and the error
    /// #N/A. The results of PRODUCT, AVERAGEA, VARA and NPV follow the rules in the source of DnaCalc/DnaCalc (MIT license).
    /// </summary>
    [TestCase("SUM(L1:L2,#NULL!)", "#NULL!")]
    [TestCase("SUM({1,#REF!},#N/A)", "#N/A")]
    [TestCase("SUM({1,#REF!},\"a\")", "#VALUE!")]
    [TestCase("SUM(L2,\"a\")", "#VALUE!")]
    [TestCase("SUM(L1:L2,1,{2,#REF!})", "#N/A")]
    [TestCase("SUM(#DIV/0!,L2,#NUM!)", "#DIV/0!")]
    [TestCase("MEDIAN(H1,\"x\",8)", "#VALUE!")]
    [TestCase("MEDIAN(H2,#DIV/0!,8)", "#DIV/0!")]
    [TestCase("MEDIAN({#DIV/0!,2},#NUM!,8)", "#NUM!")]
    [TestCase("DEVSQ(#NUM!,#DIV/0!,{2;5},8)", "#NUM!")]
    [TestCase("PRODUCT(L2,\"a\")", "#VALUE!")]
    [TestCase("AVERAGEA(L1:L2,\"a\")", "#VALUE!")]
    [TestCase("VARA(L1:L2,1,#DIV/0!)", "#DIV/0!")]
    [TestCase("NPV(0.1,L1:L2,\"a\")", "#VALUE!")]
    [TestCase("AND(L2,#DIV/0!)", "#DIV/0!")]
    [TestCase("AND({TRUE,#N/A},#DIV/0!)", "#DIV/0!")]
    [TestCase("AND(L2,\"x\",#DIV/0!)", "#DIV/0!")]
    [TestCase("AND(L2,\"x\")", "#N/A")]
    [TestCase("OR(H1,#N/A)", "#N/A")]
    [TestCase("XOR(L2,#DIV/0!)", "#DIV/0!")]
    [Issue("388")]
    [Issue("391")]
    public void Error_of_a_single_value_comes_before_an_error_in_an_array_or_a_reference(string formula, string expected)
    {
        AssertResult(formula, expected);
    }

    /// <summary>
    /// MODE also reads a single cell before larger areas. The cells L1 and L2 have a number and the error #N/A.
    /// </summary>
    [TestCase("MODE(L1:L2,H1)", "#DIV/0!")]
    [TestCase("MODE(L1:L2,K9)", "#VALUE!")]
    [TestCase("MODE((L1,L1))", "#VALUE!")]
    [TestCase("MODE((L1:L2,A1:A2),#N/A)", "#VALUE!")]
    [TestCase("MODE(#N/A,(L1:L2,A1:A2))", "#N/A")]
    [TestCase("MODE.MULT(L1:L2,\"a\")", "#N/A")]
    // A range of sheets has a different error than a union.
    [TestCase("MODE(Sheet1:Sheet2!A1)", "#REF!")]
    [TestCase("MODE(1,Sheet1:Sheet2!A1)", "#REF!")]
    [TestCase("MODE.MULT(1,Sheet1:Sheet2!A1)", "#REF!")]
    [Issue("391")]
    public void Mode_reads_single_cells_before_larger_areas(string formula, string expected)
    {
        AssertResult(formula, expected);
    }

    [TestCase("INDEX('S1:S1'!A1:B1,1,2)", 2)]
    [TestCase("IF(ISREF('S1:S1'!A1),1,0)", 1)]
    [TestCase("ROWS('S1:S1'!A1:A5)", 5)]
    [TestCase("COLUMNS(HSTACK('S1:S1'!A1:B1,9))", 3)]
    [Issue("334")]
    public void Range_of_one_sheet_is_a_reference_to_the_sheet(string formula, double expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("S1");
        ws.Cell("B1").Value = 2;

        Assert.AreEqual(expected, ws.Evaluate(formula));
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
        ws.Cell("L1").Value = 1;
        ws.Cell("L2").FormulaA1 = "NA()";
        var cell = ws.Cell("J9");

        cell.FormulaA1 = formula;

        Assert.AreEqual(expected, cell.Value.ToString());
    }
}
