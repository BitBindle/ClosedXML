using System;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

/// <summary>
/// Tests for the rules that Excel uses for the arguments of many functions: whole numbers, omitted arguments, logical values
/// and texts. The results of Excel 365 are the source of the rules.
/// </summary>
[TestFixture]
[Issue("20")]
[SetCulture("en-US")]
public class ArgumentRuleTests
{
    // The difference to the next whole number is 2^-22 or less.
    [TestCase("DATE(2024,2,9.9999999)-DATE(2024,2,10)", 0)]
    [TestCase("DATE(2024,2.9999999,1)-DATE(2024,3,1)", 0)]
    [TestCase("DATE(2023.9999999,1,1)-DATE(2024,1,1)", 0)]
    [TestCase("DATE(2024,3,-2.0000001)-DATE(2024,3,-2)", 0)]
    [TestCase("TIME(0,2.9999999,0)-TIME(0,3,0)", 0)]
    [TestCase("FACT(4.9999999)", 120)]
    [TestCase("VLOOKUP(5,{5,6,7},1.9999999,FALSE)", 6)]
    [TestCase("HLOOKUP(5,{5;6;7},2.9999999,FALSE)", 7)]
    [TestCase("INDEX({4,5,6},2.9999999)", 6)]
    [TestCase("ADDRESS(2.9999999,3.9999999)", "$D$3")]
    [TestCase("FIND(\"a\",\"banana\",2.9999999)", 4)]
    [TestCase("SEARCH(\"a\",\"banana\",2.9999999)", 4)]
    [TestCase("LEFT(\"excel\",1.9999999)", "ex")]
    [TestCase("RIGHT(\"excel\",1.9999999)", "el")]
    [TestCase("REPLACE(\"excel\",2.9999999,1,\"-\")", "ex-el")]
    [TestCase("SUBSTITUTE(\"a-a-a\",\"a\",\"x\",2.9999999)", "a-a-x")]
    [TestCase("FIXED(2.34567,2.9999999)", "2.346")]
    [TestCase("DOLLAR(2.34567,2.9999999)", "$2.346")]
    [TestCase("ROUND(2.34567,2.9999999)", 2.346)]
    [TestCase("SUM(SEQUENCE(2.9999999))", 6)]
    [TestCase("COLUMNS(SEQUENCE(1,2.9999999))", 3)]
    [TestCase("WEEKDAY(DATE(2024,1,1),1.9999999)", 1)]
    [TestCase("WEEKNUM(DATE(2024,1,7),1.9999999)", 1)]
    // The difference is larger.
    [TestCase("DATE(2024,2,9.9999997)-DATE(2024,2,9)", 0)]
    [TestCase("DATE(2024,3,-1.5)-DATE(2024,3,-2)", 0)]
    [TestCase("FACT(4.9999997)", 24)]
    [TestCase("INDEX({4,5,6},2.9999997)", 5)]
    // Excel removes the fraction in these functions.
    [TestCase("MID(\"excel\",1.9999999,2)", "ex")]
    [TestCase("REPT(\"a\",2.9999999)", "aa")]
    [TestCase("COMBIN(4.9999999,2)", 6)]
    [TestCase("ROUNDUP(2.34567,1.9999999)", 2.4)]
    [TestCase("CHOOSE(1.9999999,\"a\",\"b\")", "a")]
    public void Nearly_whole_argument_is_next_whole_number(string formula, object expected)
    {
        Assert.AreEqual(expected, Evaluate(formula));
    }

    [Test]
    public void Database_field_that_is_nearly_whole_number_is_next_column()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new object[] { new object[] { "k", "x", "y" }, new object[] { 1, 10, 100 }, new object[] { 2, 20, 200 } });
        ws.Cell("E1").Value = "k";
        ws.Cell("E2").Value = 2;
        ws.Cell("F1").Value = 2.9999999;
        ws.Cell("G1").FormulaA1 = "DSUM(A1:C3,F1,E1:E2)";
        Assert.AreEqual(200, ws.Cell("G1").Value);

        ws.Cell("F1").Value = 2.9999997;
        Assert.AreEqual(20, ws.Cell("G1").Value);
    }

    // The date and the time of the serial number have whole seconds.
    [TestCase("DAY(45000.9999999)", 16)]
    [TestCase("DAY(45000.999995)", 16)]
    [TestCase("DAY(45000.99999)", 15)]
    [TestCase("MONTH(45016.9999999)", 4)]
    [TestCase("YEAR(45291.9999999)", 2024)]
    [TestCase("WEEKDAY(45000.9999999)", 5)]
    [TestCase("DAYS360(45000.9999999,45016)", 15)]
    [TestCase("DAYS360(45000,45015.9999999)", 16)]
    [TestCase("HOUR(0.249999999)", 6)]
    [TestCase("MINUTE(0.249999999)", 0)]
    [TestCase("HOUR(0.24999)", 5)]
    [TestCase("YEAR(2958465.99)", 9999)]
    [TestCase("YEAR(2958465.999999)", XLError.NumberInvalid)]
    [TestCase("HOUR(2958465.999999)", XLError.NumberInvalid)]
    [TestCase("HOUR(-0.0000001)", XLError.NumberInvalid)]
    [TestCase("DAY(-0.0000001)", XLError.NumberInvalid)]
    public void Parts_of_date_and_time_use_nearest_second(string formula, object expected)
    {
        Assert.AreEqual(expected, Evaluate(formula));
    }

    [TestCase("CEILING.MATH(2.2,,)", 3)]
    [TestCase("CEILING.MATH(-2.5,,)", -2)]
    [TestCase("CEILING.MATH(-2.5,,1)", -3)]
    [TestCase("FLOOR.MATH(2.5,,)", 2)]
    [TestCase("FLOOR.MATH(-2.5,,1)", -2)]
    [TestCase("FIXED(2.344,)", "2.34")]
    [TestCase("FIXED(2345.678,,)", "2,345.68")]
    [TestCase("FIXED(2345.678,,TRUE)", "2345.68")]
    [TestCase("ADDRESS(3,2,,)", "$B$3")]
    [TestCase("ADDRESS(3,2,,FALSE)", "R3C2")]
    [TestCase("ADDRESS(3,2,,,\"T\")", "T!$B$3")]
    [TestCase("DEC2BIN(6,)", "110")]
    [TestCase("HEX2OCT(\"A\",)", "12")]
    [TestCase("WEEKNUM(10,)", 2)]
    [TestCase("TEXTJOIN(\"-\",,\"x\",\"\",\"y\")", "x-y")]
    [TestCase("PERCENTRANK.INC({1,2,3},2,)", 0.5)]
    [TestCase("PERCENTRANK.EXC({1,2,3},2,)", 0.5)]
    [TestCase("XIRR({-10,20},{1,366},)-XIRR({-10,20},{1,366})", 0)]
    [TestCase("ACCRINTM(1,366,0.1,)", 100)]
    [TestCase("ACCRINT(39508,39691,39569,0.1,,2)-ACCRINT(39508,39691,39569,0.1,1000,2)", 0)]
    [TestCase("COUNT(EXPAND({1,2},2,3,))", 2)]
    [TestCase("COUNT(EXPAND({1,2},2,3,5))", 6)]
    // A blank cell is zero, also where an omitted argument has a default value.
    [TestCase("CEILING.MATH(2.2,Z9)", 0)]
    [TestCase("FIXED(2.344,Z9)", "2")]
    [TestCase("ADDRESS(3,2,Z9)", XLError.IncompatibleValue)]
    [TestCase("ADDRESS(3,2,1,TRUE,Z9)", "!$B$3")]
    [TestCase("DEC2BIN(6,Z9)", XLError.NumberInvalid)]
    public void Omitted_optional_argument_has_default_value(string formula, object expected)
    {
        Assert.AreEqual(expected, Evaluate(formula));
    }

    [Test]
    public void New_items_of_expand_are_zero_when_padding_is_omitted()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").SetDynamicFormulaA1("EXPAND({1,2},2,3,)");
        ws.RecalculateAllFormulas();
        Assert.AreEqual("1|2|0;0|0|0", SpilledText.Get(ws, "A1"));
    }

    [TestCase("EDATE(,3)")]
    [TestCase("EDATE(45000,)")]
    [TestCase("EOMONTH(,1)")]
    [TestCase("NETWORKDAYS(,9)")]
    [TestCase("NETWORKDAYS.INTL(4,)")]
    [TestCase("WORKDAY(4,)")]
    [TestCase("WORKDAY.INTL(,4)")]
    [TestCase("WEEKNUM(,)")]
    [TestCase("YEARFRAC(4,)")]
    [TestCase("DEC2BIN(,3)")]
    [TestCase("OCT2HEX(,3)")]
    [TestCase("CONVERT(,\"g\",\"kg\")")]
    [TestCase("CUMIPMT(0.1,5,100,1,1,)")]
    [TestCase("CUMPRINC(,5,100,1,1,0)")]
    [TestCase("DOLLARDE(,4)")]
    [TestCase("DOLLARFR(,4)")]
    [TestCase("EFFECT(,4)")]
    [TestCase("NOMINAL(,4)")]
    [TestCase("FVSCHEDULE(,{0.2})")]
    [TestCase("XIRR(,{1,366})")]
    [TestCase("XNPV(,{1,2},{1,2})")]
    [TestCase("COUPNUM(,45000,2)")]
    [TestCase("PRICE(,45000,0.1,0.1,100,2)")]
    [TestCase("TBILLEQ(,90,0.1)")]
    [TestCase("ACCRINTM(,45000,0.1,100)")]
    [TestCase("ACCRINT(39508,39691,39569,0.1,1000,)")]
    [TestCase("ACCRINT(39508,39691,39569,0.1,,)")]
    [TestCase("GCD(,4)")]
    [TestCase("LCM(,4)")]
    [TestCase("MULTINOMIAL(,4)")]
    [TestCase("QUOTIENT(,4)")]
    [TestCase("MROUND(4,)")]
    [TestCase("RANDBETWEEN(,1)")]
    [TestCase("SERIESSUM(,1,1,{1})")]
    public void Omitted_required_argument_is_no_value_available(string formula)
    {
        Assert.AreEqual(XLError.NoValueAvailable, Evaluate(formula));
    }

    [TestCase("EDATE(Z9,1)", 31)]
    [TestCase("GCD(Z9,4)", 4)]
    [TestCase("QUOTIENT(Z9,4)", 0)]
    [TestCase("DEC2BIN(Z9)", "0")]
    public void Blank_cell_is_not_omitted_argument(string formula, object expected)
    {
        Assert.AreEqual(expected, Evaluate(formula));
    }

    [TestCase("MROUND(TRUE,2)")]
    [TestCase("MROUND(A1,2)")]
    [TestCase("QUOTIENT(6,TRUE)")]
    [TestCase("FACTDOUBLE(TRUE)")]
    [TestCase("SQRTPI(A1)")]
    [TestCase("WEEKNUM(TRUE)")]
    [TestCase("WEEKNUM(45000,TRUE)")]
    [TestCase("WEEKNUM(45000,A1)")]
    [TestCase("WORKDAY(45000,TRUE)")]
    [TestCase("WORKDAY.INTL(45000,TRUE)")]
    [TestCase("RANDBETWEEN(FALSE,1)")]
    [TestCase("CUMIPMT(TRUE,5,100,1,1,0)")]
    [TestCase("CUMPRINC(0.1,5,100,1,1,TRUE)")]
    [TestCase("XNPV(TRUE,{1,2},{1,2})")]
    [TestCase("XIRR({-10,11},{1,366},A1)")]
    [TestCase("SERIESSUM(A1,1,1,{1})")]
    [TestCase("SERIESSUM(2,A1,1,{1})")]
    [TestCase("SERIESSUM(2,1,A1,{1})")]
    public void Logical_value_is_not_number(string formula)
    {
        Assert.AreEqual(XLError.IncompatibleValue, Evaluate(formula));
    }

    [TestCase("WEEKNUM(1/0,TRUE)")]
    [TestCase("MROUND(1/0,TRUE)")]
    [TestCase("XNPV(1/0,{1,2},{1,2})")]
    public void First_error_is_before_logical_value(string formula)
    {
        Assert.AreEqual(XLError.DivisionByZero, Evaluate(formula));
    }

    // Three digits are between two separators of thousands, and three digits or more are after the last one.
    [TestCase("en-US", "2,500", 2500)]
    [TestCase("en-US", "3,7000", 37000)]
    [TestCase("en-US", "0450,000", 450000)]
    [TestCase("en-US", "-2,500.25", -2500.25)]
    [TestCase("en-US", "$2,500", 2500)]
    [TestCase("en-US", "2,500E2", 250000)]
    [TestCase("en-US", "2,500%", 25)]
    [TestCase("it-IT", "2.500", 2500)]
    [TestCase("it-IT", "2,5", 2.5)]
    [TestCase("da-DK", "1.250 kr.", 1250)]
    [TestCase("en-US", "2,500,125", 2500125)]
    [TestCase("en-US", "2,500,1250.5", 25001250.5)]
    [TestCase("en-US", "$2,500,125", 2500125)]
    [TestCase("en-US", "2,500,125%", 25001.25)]
    [TestCase("fr-FR", "2\u202F500\u202F125", 2500125)]
    [TestCase("en-IN", "25,00,125", 2500125)] // The culture has groups of two digits
    [TestCase("en-IN", "2,500,125", 2500125)]
    [TestCase("en-IN", "2,5,125", XLError.IncompatibleValue)]
    [TestCase("en-US", "25,00,125", XLError.IncompatibleValue)]
    [TestCase("en-US", "2,5,125", XLError.IncompatibleValue)]
    [TestCase("en-US", "2,,125", XLError.IncompatibleValue)]
    [TestCase("en-IN", "2,,125", XLError.IncompatibleValue)]
    [TestCase("en-US", "2,5000,125", XLError.IncompatibleValue)]
    [TestCase("en-US", "2,500,125,1,500", XLError.IncompatibleValue)]
    [TestCase("en-US", "25,00,125%", XLError.IncompatibleValue)]
    // A text with points is a date in German.
    [TestCase("de-DE", "17.5.2024", 45429)]
    [TestCase("de-DE", "3.4.2025", 45750)]
    [TestCase("de-DE", "2.500.125", 2500125)]
    [TestCase("it-IT", "17.5.2024", XLError.IncompatibleValue)]
    [TestCase("nl-NL", "3.4.2025", XLError.IncompatibleValue)]
    [TestCase("en-US", "3,7", XLError.IncompatibleValue)]
    [TestCase("en-US", "12,50", XLError.IncompatibleValue)]
    [TestCase("en-US", "2,500,1", XLError.IncompatibleValue)]
    [TestCase("en-US", "3,7.5", XLError.IncompatibleValue)]
    [TestCase("en-US", "3,7E2", XLError.IncompatibleValue)]
    [TestCase("en-US", "1,5%", XLError.IncompatibleValue)]
    [TestCase("it-IT", "3.7", XLError.IncompatibleValue)]
    [TestCase("it-IT", "2024.5.17", XLError.IncompatibleValue)]
    // The digits before the separator are not only zeros.
    [TestCase("en-US", "0,750", XLError.IncompatibleValue)]
    [TestCase("en-US", "00,750", XLError.IncompatibleValue)]
    public void Text_with_separator_of_thousands_is_number_only_with_three_digits(string culture, string text, object expected)
    {
        using var _ = new CultureScope(culture);
        Assert.AreEqual(expected, Evaluate($"VALUE(\"{text}\")"));
        Assert.AreEqual(expected, Evaluate($"\"{text}\"*1"));
    }

    [Test]
    public void Criterion_with_wrong_separator_of_thousands_is_text()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = 37;
        ws.Cell("A2").Value = "3,7";
        ws.Cell("A3").Value = "3,7";
        Assert.AreEqual(2, ws.Evaluate("COUNTIF(A1:A3,\"3,7\")"));
    }

    private static XLCellValue Evaluate(string formula)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = true;
        return ws.Evaluate(formula);
    }

    private sealed class CultureScope : IDisposable
    {
        private readonly System.Globalization.CultureInfo _previous = System.Globalization.CultureInfo.CurrentCulture;

        internal CultureScope(string culture) => System.Globalization.CultureInfo.CurrentCulture = System.Globalization.CultureInfo.GetCultureInfo(culture);

        public void Dispose() => System.Globalization.CultureInfo.CurrentCulture = _previous;
    }
}
