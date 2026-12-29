using ClosedXML.Excel;
using NUnit.Framework;
using System.Collections.Generic;
using System.Linq;

namespace ClosedXML.Tests.Excel.CalcEngine;

/// <summary>
/// Tests for functions that refuse a reference to more than one cell or a range of sheets. The expected values are recorded
/// results of Excel in the repository DnaCalc/DnaCalc (MIT license).
/// </summary>
[TestFixture]
[Issue("375")]
public class RefusedRangeTests
{
    /// <summary>
    /// Functions of the former Analysis ToolPak, and the number of their required parameters.
    /// </summary>
    private static readonly (int Parameters, string Functions)[] ToolPakFunctions =
    [
        (1, "BIN2DEC BIN2HEX BIN2OCT DEC2BIN DEC2HEX DEC2OCT DELTA ERF ERF.PRECISE ERFC ERFC.PRECISE FACTDOUBLE GESTEP HEX2BIN HEX2DEC"),
        (1, "HEX2OCT IMABS IMAGINARY IMARGUMENT IMCONJUGATE IMCOS IMCOSH IMCOT IMCSC IMCSCH IMEXP IMLN IMLOG10 IMLOG2 IMREAL IMSEC"),
        (1, "IMSECH IMSIN IMSINH IMSQRT IMTAN OCT2BIN OCT2DEC OCT2HEX SQRTPI WEEKNUM"),
        (2, "BESSELI BESSELJ BESSELK BESSELY COMPLEX DOLLARDE DOLLARFR EDATE EFFECT EOMONTH IMDIV IMPOWER IMSUB MROUND NETWORKDAYS"),
        (2, "NETWORKDAYS.INTL NOMINAL QUOTIENT RANDBETWEEN WORKDAY WORKDAY.INTL YEARFRAC"),
        (3, "CONVERT COUPDAYBS COUPDAYS COUPDAYSNC COUPNCD COUPNUM COUPPCD TBILLEQ TBILLPRICE TBILLYIELD"),
        (4, "ACCRINTM DISC INTRATE PRICEDISC RECEIVED YIELDDISC"),
        (5, "DURATION MDURATION PRICEMAT YIELDMAT"),
        (6, "ACCRINT AMORDEGRC AMORLINC CUMIPMT CUMPRINC PRICE YIELD"),
        (7, "ODDLPRICE ODDLYIELD"),
        (8, "ODDFPRICE ODDFYIELD"),
    ];

    private static IEnumerable<TestCaseData> ToolPakCalls()
    {
        foreach (var (parameters, functions) in ToolPakFunctions)
        {
            foreach (var function in functions.Split(' '))
                yield return new TestCaseData(function, parameters);
        }
    }

    [TestCaseSource(nameof(ToolPakCalls))]
    public void Analysis_toolpak_function_refuses_reference_to_more_than_one_cell(string function, int parameters)
    {
        using var wb = CreateWorkbook();
        for (var position = 0; position < parameters; ++position)
        {
            foreach (var range in new[] { "$A$1:$A$3", "Jan:Mar!$A$1" })
            {
                // Some functions check that the second date is later before they read the next argument.
                var arguments = Enumerable.Range(0, parameters).Select(i => i == position ? range : i == 1 ? "2" : "1");
                var formula = $"{function}({string.Join(",", arguments)})";
                Assert.AreEqual(XLError.IncompatibleValue, Calculate(wb, formula), formula);
                Assert.AreEqual(XLError.IncompatibleValue, CalculateDynamic(wb, formula), formula);
            }
        }
    }

    [TestCase("MROUND(+$A$1:$A$3,2)", 6)]
    [TestCase("MROUND(2,+$A$1:$A$3)", 0)]
    [TestCase("QUOTIENT(+$A$1:$A$3,2)", 2)]
    [TestCase("QUOTIENT(12,+$A$1:$A$3)", 2)]
    [TestCase("MROUND($A$2:$A$2,2)", 6)]
    [TestCase("SUM(+$A$1:$A$3)", 5)]
    public void Unary_plus_has_implicit_intersection(string formula, double expected)
    {
        using var wb = CreateWorkbook();
        Assert.AreEqual(expected, Calculate(wb, formula));
    }

    [Test]
    public void Unary_plus_makes_array_from_range_in_array_formula()
    {
        using var wb = CreateWorkbook();
        Assert.AreEqual(12, Calculate(wb, "SUMPRODUCT(MROUND(+$A$1:$A$3,2))"));
        Assert.AreEqual(3, CalculateDynamic(wb, "SUM(QUOTIENT(+$A$1:$A$3,2))"));
        Assert.AreEqual(XLError.CellReference, CalculateDynamic(wb, "SUM(+Jan:Mar!$A$1)"));
        Assert.AreEqual(XLError.IncompatibleValue, CalculateDynamic(wb, "SUM(+($A$1,$A$3))"));
    }

    [TestCase("SUMPRODUCT(MROUND($A$1:$A$3,2))")]
    [TestCase("SUMPRODUCT(QUOTIENT($A$1:$A$3,2))")]
    [TestCase("MROUND(INDEX($A$1:$A$3,0),2)")]
    [TestCase("QUOTIENT(IF(TRUE,$A$1:$A$3,$A$1:$A$3),2)")]
    public void Refused_range_can_be_result_of_function(string formula)
    {
        using var wb = CreateWorkbook();
        Assert.AreEqual(XLError.IncompatibleValue, Calculate(wb, formula));
    }

    // The result of Excel is not recorded.
    [Test]
    public void Operator_refuses_sheet_range_from_xlookup()
    {
        using var wb = CreateWorkbook();
        Assert.AreEqual(XLError.CellReference, Calculate(wb, "XLOOKUP(9,{1,2},{5,6},Jan:Mar!A1)*2"));
    }

    [TestCase("CONCAT(Jan:Mar!A1)", "123")]
    [TestCase("CONCAT(1,Jan:Mar!A1)", "1123")]
    [TestCase("TEXTJOIN(1,1,Jan:Mar!A1)", "11213")]
    public void Text_function_reads_each_sheet(string formula, string expected)
    {
        using var wb = CreateWorkbook();
        Assert.AreEqual(expected, Calculate(wb, formula));
    }

    [Test]
    public void Concat_skips_blank_cells_of_full_sheet()
    {
        using var wb = CreateWorkbook();
        Assert.AreEqual("1", Calculate(wb, "CONCAT(Jan!A1:XFD1048576)"));
        Assert.AreEqual(XLError.IncompatibleValue, Calculate(wb, "CONCAT((A1,A3))"));
    }

    [TestCase("ISFORMULA(Jan:Mar!A1)")]
    [TestCase("N(Jan:Mar!A1)")]
    [TestCase("T(Jan:Mar!A1)")]
    [TestCase("PHONETIC(Jan:Mar!A1)")]
    [TestCase("IRR(Jan:Mar!A1)")]
    [TestCase("FVSCHEDULE(1,Jan:Mar!A1)")]
    [TestCase("IMPRODUCT(Jan:Mar!A1)")]
    [TestCase("IMSUM(1,Jan:Mar!A1)")]
    [TestCase("GCD(Jan:Mar!A1)")]
    [TestCase("LCM(1,Jan:Mar!A1)")]
    [TestCase("MULTINOMIAL(1,Jan:Mar!A1)")]
    [TestCase("NETWORKDAYS(1,1,Jan:Mar!A1)")]
    [TestCase("WORKDAY(1,1,Jan:Mar!A1)")]
    [TestCase("SERIESSUM(1,1,1,Jan:Mar!A1)")]
    [TestCase("XIRR(Jan:Mar!A1,1)")]
    [TestCase("XIRR(1,Jan:Mar!A1)")]
    [TestCase("XNPV(1,1,Jan:Mar!A1)")]
    [TestCase("SUBTOTAL(1,Jan:Mar!A1)")]
    [TestCase("SUBTOTAL(1,A1:A3,Jan:Mar!A1)")]
    [TestCase("SUBTOTAL(2,Jan:Mar!A1)")]
    [TestCase("SUBTOTAL(3,Jan:Mar!A1)")]
    [TestCase("SUBTOTAL(3,A1:A3,Jan:Mar!A1)")]
    [TestCase("SUBTOTAL(102,Jan:Mar!A1)")]
    [TestCase("SUBTOTAL(103,Jan:Mar!A1)")]
    [TestCase("HLOOKUP(1,Jan:Mar!A1,1)")]
    [TestCase("VLOOKUP(1,Jan:Mar!A1,1)")]
    [TestCase("LOOKUP(1,Jan:Mar!A1)")]
    [TestCase("MATCH(1,Jan:Mar!A1)")]
    public void Function_refuses_range_of_sheets(string formula)
    {
        using var wb = CreateWorkbook();
        Assert.AreEqual(XLError.IncompatibleValue, Calculate(wb, formula));
        Assert.AreEqual(XLError.IncompatibleValue, CalculateDynamic(wb, formula));
    }

    [TestCase("MODE(Jan:Mar!A1)")]
    [TestCase("MODE(1,Jan:Mar!A1)")]
    [TestCase("MODE.MULT(1,Jan:Mar!A1)")]
    [TestCase("MODE.SNGL(1,Jan:Mar!A1)")]
    [TestCase("F.TEST(Jan:Mar!A1,1)")]
    [TestCase("FTEST(1,Jan:Mar!A1)")]
    [TestCase("ARRAYTOTEXT(Jan:Mar!A1)")]
    [TestCase("EXPAND(Jan:Mar!A1,1)")]
    [TestCase("SORT(Jan:Mar!A1)")]
    [TestCase("SORTBY(1,Jan:Mar!A1)")]
    [TestCase("UNIQUE(Jan:Mar!A1)")]
    [TestCase("WRAPCOLS(Jan:Mar!A1,1)")]
    [TestCase("WRAPROWS(Jan:Mar!A1,1)")]
    [TestCase("IF(1,Jan:Mar!A1)")]
    [TestCase("CHOOSE(1,Jan:Mar!A1)")]
    [TestCase("SUBTOTAL(Jan:Mar!A1,A1:A3)")]
    [TestCase("VLOOKUP(Jan:Mar!A1,1,1)")]
    public void Range_of_sheets_is_reference_error(string formula)
    {
        using var wb = CreateWorkbook();
        Assert.AreEqual(XLError.CellReference, Calculate(wb, formula));
    }

    // The recorded results are in the repository libraz/formulon.
    [TestCase("IF(TRUE,Jan:Mar!A1)")]
    [TestCase("CHOOSE(1,Jan:Mar!A1)")]
    public void Range_of_sheets_from_function_is_value_error_in_dynamic_formula(string formula)
    {
        using var wb = CreateWorkbook();
        Assert.AreEqual(XLError.IncompatibleValue, CalculateDynamic(wb, formula));
    }

    [TestCase("MATCH(2,#REF!,#N/A)", XLError.CellReference)]
    [TestCase("LOOKUP(1,#DIV/0!,)", XLError.DivisionByZero)]
    [TestCase("VLOOKUP(1,#REF!,1)", XLError.CellReference)]
    public void Lookup_returns_error_value_of_table(string formula, XLError expected)
    {
        using var wb = CreateWorkbook();
        Assert.AreEqual(expected, Calculate(wb, formula));
    }

    [TestCase("SUBTOTAL({2;3},Jan:Mar!A1)", XLError.IncompatibleValue)]
    [TestCase("SUBTOTAL({1;103},A1:A3,Jan:Mar!A1)", XLError.IncompatibleValue)]
    [TestCase("VLOOKUP({1;2},Jan:Mar!A1,1)", XLError.IncompatibleValue)]
    [TestCase("HLOOKUP({1;2},Jan:Mar!A1,1)", XLError.IncompatibleValue)]
    [TestCase("LOOKUP({1;2},Jan:Mar!A1)", XLError.IncompatibleValue)]
    [TestCase("MATCH({1;2},Jan:Mar!A1)", XLError.IncompatibleValue)]
    [TestCase("VLOOKUP({1;2},#REF!,1)", XLError.CellReference)]
    [TestCase("HLOOKUP({1;2},#REF!,1)", XLError.CellReference)]
    [TestCase("IMSUM(1,Jan:Mar!A1,2)", XLError.IncompatibleValue)]
    [TestCase("WORKDAY({1;2},1,Jan:Mar!A1)", XLError.IncompatibleValue)]
    public void Each_item_of_an_array_has_the_error_of_the_range(string formula, XLError expected)
    {
        using var wb = CreateWorkbook();
        var ws = wb.Worksheet("Data");
        ws.Cell("L2").SetDynamicFormulaA1(formula);

        Assert.AreEqual(expected, ws.Cell("L2").Value);
        if (formula.Contains('{'))
            Assert.AreEqual(expected, ws.Cell("L3").Value);
    }

    // The cell J2 uses the weekend in A2, and the array formula has one result for each weekend. Not recorded.
    [TestCase("WORKDAY.INTL(3,1,$A$1:$A$3)", 6, 4)]
    [TestCase("NETWORKDAYS.INTL(3,6,$A$1:$A$3)", 2, 4)]
    public void Weekend_can_be_a_range(string formula, double normal, double firstItem)
    {
        using var wb = CreateWorkbook();
        Assert.AreEqual(normal, Calculate(wb, formula));
        Assert.AreEqual(firstItem, CalculateDynamic(wb, formula));
    }

    [TestCase("SUBTOTAL(2,#REF!)", XLError.CellReference)]
    [TestCase("SUBTOTAL(103,A1:A3,#DIV/0!)", XLError.DivisionByZero)]
    public void Count_of_subtotal_returns_an_argument_that_is_an_error(string formula, XLError expected)
    {
        using var wb = CreateWorkbook();
        Assert.AreEqual(expected, Calculate(wb, formula));
    }

    private static XLWorkbook CreateWorkbook()
    {
        var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Data");
        ws.Cell("A1").Value = 1;
        ws.Cell("A2").Value = 5;
        ws.Cell("A3").Value = 3;
        wb.AddWorksheet("Jan").Cell("A1").Value = 1;
        wb.AddWorksheet("Feb").Cell("A1").Value = 2;
        wb.AddWorksheet("Mar").Cell("A1").Value = 3;
        return wb;
    }

    private static XLCellValue Calculate(XLWorkbook wb, string formula)
    {
        var cell = wb.Worksheet("Data").Cell("J2");
        cell.FormulaA1 = formula;
        return cell.Value;
    }

    private static XLCellValue CalculateDynamic(XLWorkbook wb, string formula)
    {
        var cell = wb.Worksheet("Data").Cell("L2");
        cell.SetDynamicFormulaA1(formula);
        return cell.Value;
    }
}
