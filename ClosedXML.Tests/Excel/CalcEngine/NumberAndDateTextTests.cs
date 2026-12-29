using System;
using System.Globalization;
using ClosedXML.Excel;
using ClosedXML.Excel.CalcEngine;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

/// <summary>
/// Texts that a formula reads as a number, a date or a time. Most results for the culture of South Africa are recorded results
/// of Excel in the repository <c>DnaCalc/DnaCalc</c>, in the year 2026. Most results of the other cultures follow the same rules
/// without a record.
/// </summary>
[TestFixture]
[Issue("387")]
public class NumberAndDateTextTests
{
    [TestCase("12", 12)]
    [TestCase("-12", -12)]
    [TestCase(" 12 ", 12)]
    [TestCase("1 234.5", 1234.5)]
    [TestCase("12 34", null)]
    [TestCase("1,234", null)]
    [TestCase("R12", 12)]
    [TestCase("R 12", 12)]
    [TestCase("-R12", -12)]
    [TestCase("R-12", -12)]
    [TestCase("(12)", -12)]
    [TestCase("(R12)", -12)]
    [TestCase("12%", 0.12)]
    [TestCase("%12", 0.12)]
    [TestCase("-12%", -0.12)]
    [TestCase("1.5E3", 1500)]
    [TestCase("$12", null)]
    [TestCase("12R", null)]
    [TestCase("1 1/2", 1.5)]
    [TestCase("-1 1/2", -1.5)]
    [TestCase("2024.01.05", null)]
    [TestCase("TRUE", null)]
    [TestCase("1e5", 100000)]
    [TestCase(".5", 0.5)]
    [TestCase("5.", 5)]
    [TestCase("1..5", null)]
    [TestCase("-", null)]
    [TestCase("1 000 000", 1000000)]
    [TestCase("1 00", null)]
    [TestCase("1 2345", 12345)]
    [TestCase("R 1 234.50", 1234.5)]
    [TestCase("- 12", -12)]
    [TestCase("12-", null)]
    [TestCase("1 3/2", 2.5)]
    [TestCase("1 1/0", null)]
    [TestCase("2024 01 05", null)]
    [TestCase("Jan-2020", 43831)]
    [TestCase("12345678901234567", 1.23456789012345E16)]
    [TestCase("+R12", 12)]
    [TestCase("R+12", 12)]
    [TestCase("(-12)", null)]
    [TestCase("(12%)", -0.12)]
    [TestCase("12 %", 0.12)]
    [TestCase("1.5 E3", null)]
    [TestCase("R", null)]
    [TestCase("1 0000", 10000)]
    [TestCase("1 234 56", null)]
    [TestCase("1 a 2020", null)]
    [TestCase(" - 93.0", -93)]
    [TestCase("( 80.9 )", -80.9)]
    [TestCase("( 10 % )", -0.1)]
    [TestCase("% ( 39 )", -0.39)]
    [TestCase("+% 94", 0.94)]
    [TestCase("R12%", null)]
    [TestCase("R1 R", null)]
    [TestCase("R1\u20AC", null)]
    [TestCase("12 €", 12)]
    [TestCase("€ 12", 12)]
    [TestCase("€12%", null)]
    [TestCase("0.0e-308", null)]
    [TestCase("0.0e309", 0)]
    [TestCase("0E-309", null)]
    [TestCase("0E-308", 0)]
    [TestCase("0.00e-307%", null)]
    [TestCase("1 1/2%", 0.015)]
    public void Number_text_has_the_value_of_Excel(string text, double? expected)
    {
        AssertValue(text, CreateSouthAfrica(), expected);
    }

    [TestCase("3/4", 46085)]
    [TestCase("1/2", 46024)]
    [TestCase("13/2", 46066)]
    [TestCase("2024/01/05", 45296)]
    [TestCase("2024-01-05", 45296)]
    [TestCase("24/1/5", 45296)]
    [TestCase("05/01/2024", null)]
    [TestCase("2024/13/01", null)]
    [TestCase("2024/02/30", null)]
    [TestCase("2024/02/29", 45351)]
    [TestCase("1900/02/29", 60)]
    [TestCase("12:30", 0.5208333333333334)]
    [TestCase("12:30:15", 0.5210069444444444)]
    [TestCase("12:30:15.5", 0.5210127314814815)]
    [TestCase("25:00", 1.0416666666666667)]
    [TestCase("12:60", 0.5416666666666666)]
    [TestCase("1:2:3", 0.043090277777777776)]
    [TestCase("12:30 pm", 0.5208333333333334)]
    [TestCase("12 pm", 0.5)]
    [TestCase("12pm", null)]
    [TestCase("12:30PM", null)]
    [TestCase("12:30 a", 0.020833333333333332)]
    [TestCase("0:30 am", 0.020833333333333332)]
    [TestCase("13:30 pm", null)]
    [TestCase("2024/01/05 12:30", 45296.520833333336)]
    [TestCase("12:30 2024/01/05", 45296.520833333336)]
    [TestCase("1 jan 2020", 43831)]
    [TestCase("1 jan", 46023)]
    [TestCase("jan 2020", 43831)]
    [TestCase("jan 20", 46042)]
    [TestCase("jan-20", 46042)]
    [TestCase("1-jan-2020", 43831)]
    [TestCase("jan 1 2020", null)]
    [TestCase("jan 1, 2020", null)]
    [TestCase("1 january, 2020", 43831)]
    [TestCase("2020 jan 1", null)]
    [TestCase("1 jan 29", 47119)]
    [TestCase("1 jan 30", 10959)]
    [TestCase("Mon 1 jan 2020", null)]
    [TestCase("1st jan 2020", null)]
    [TestCase("2020/1", 43831)]
    [TestCase("1/2020", null)]
    [TestCase("2020/12", 44166)]
    [TestCase("1/13", 46035)]
    [TestCase("2/29", null)]
    [TestCase("1:30:00 PM", 0.5625)]
    [TestCase("1 jan 2020 10:30", 43831.4375)]
    [TestCase("2020-1-2 10:30", 43832.4375)]
    [TestCase("2020-01-02T10:30", null)]
    [TestCase("jan 32", 11689)]
    [TestCase("feb 30", 10990)]
    [TestCase("30/2", 10990)]
    [TestCase("1/32", null)]
    [TestCase("0/5", null)]
    [TestCase("2024/1/5 25:00", 45297.041666666664)]
    [TestCase("12:30 pm 1 jan 2020", 43831.520833333336)]
    [TestCase("12:99", 0.56875)]
    [TestCase("100:00", 4.166666666666667)]
    [TestCase("12345:00", null)]
    [TestCase("1899/12/31", null)]
    [TestCase("2024/01-05", 45296)]
    [TestCase("1 jan, 2020", 43831)]
    [TestCase("jan, 2020", null)]
    [TestCase("1,jan 2020", null)]
    [TestCase("2020-jan-1", null)]
    [TestCase("1-13", 46035)]
    [TestCase("13-1", 46035)]
    [TestCase("2020-1", 43831)]
    [TestCase("0.5 12:00", null)]
    [TestCase("12:30:15 pm", 0.5210069444444444)]
    [TestCase("1 jan 10000", null)]
    [TestCase("29 feb 2023", null)]
    [TestCase("1 dec 99 23:59:59", 36495.99998842592)]
    [TestCase("12:", 0.5)]
    [TestCase(":30", null)]
    [TestCase("1:30:", 0.0625)]
    [TestCase("10:30 a", 0.4375)]
    [TestCase("10:30 p", 0.9375)]
    [TestCase("1jan5", 38353)]
    [TestCase("jan1", 46023)]
    [TestCase("1 1/2 a", null)]
    [TestCase("10:30 a.m.", null)]
    public void Date_text_has_the_value_of_Excel(string text, double? expected)
    {
        AssertValue(text, CreateSouthAfrica(), expected);
    }

    // The names of the months are in the language of the culture.
    [TestCase("de-DE", "1. Mai 2020", 43952)]
    [TestCase("de-DE", "1 March 2020", null)]
    [TestCase("en-GB", "1 March 2020", 43891)]
    [TestCase("ja-JP", "1 March 2020", 43891)]
    // The first number is the day in en-GB. Two numbers are a day and a month, or else a month and a year.
    [TestCase("en-GB", "1/3", 46082)]
    [TestCase("en-GB", "13/1", 46035)]
    [TestCase("en-GB", "2/13", 41306)]
    [TestCase("en-GB", "1/30", 10959)]
    [TestCase("en-GB", "31/4", null)]
    [TestCase("en-GB", "2020/1", null)]
    [TestCase("en-GB", "1/2020", 43831)]
    [TestCase("en-GB", "Mar 1", 36951)]
    [TestCase("en-GB", "1/13/2020", null)]
    [TestCase("en-GB", "1/3/2020 12:00", 43891.5)]
    [TestCase("en-US", "1/3", 46025)]
    [TestCase("en-US", "13/1", null)]
    [TestCase("en-US", "1/0", 36526)]
    [TestCase("en-US", "1/2020", 43831)]
    [TestCase("en-US", "2020/1/3", 43833)]
    [TestCase("en-US", "13/1/2020", null)]
    [TestCase("en-US", "1/003/2020", null)]
    [TestCase("en-US", "Jan 5, 2024", 45296)]
    [TestCase("en-US", "feb-29", 47150)] // 2026 is not a leap year, so 29 is a year
    [TestCase("en-US", "Jan 5 Feb", null)]
    [TestCase("en-US", "Jan Feb", null)]
    [TestCase("en-US", "1 Jan Feb", null)]
    [TestCase("en-US", "1 Foo", null)]
    [TestCase("en-US", "1/2/3/4", null)]
    [TestCase("en-US", "12,34,567", null)]
    [TestCase("en-IN", "12,34,567", 1234567)]
    // The point is a separator of a date in German and in Finnish. It is also the separator of a time in the culture fi-FI of .NET, but
    // not in a text. A check workbook has the results of Excel for 18:30, 18.30 and 18.30.15 in Finnish. The other results in Finnish,
    // Danish and Indonesian are not recorded.
    [TestCase("de-DE", "1.2.2020", 43862)]
    [TestCase("de-DE", "10.30", 11232)]
    [TestCase("fi-FI", "18:30", 18.5 / 24)]
    [TestCase("fi-FI", "18.30", null)]
    [TestCase("fi-FI", "18.30.15", null)]
    [TestCase("fi-FI", "16.48.00", null)]
    [TestCase("fi-FI", "10.30", 11232)]
    [TestCase("fi-FI", "1.2.2020 18:30", 43862 + 18.5 / 24)]
    [TestCase("fi-FI", "1.2.2020 18.30", null)]
    [TestCase("fi-FI", "1-Mar-2020", 44136)] // The start of "marraskuu", also a recorded result.
    [TestCase("da-DK", "18:30", 18.5 / 24)]
    [TestCase("da-DK", "18.30.15", null)]
    [TestCase("id-ID", "18:30", 18.5 / 24)]
    [TestCase("id-ID", "18.30.15", null)]
    // Excel reads the euro in each culture, but a different currency only in its own culture.
    [TestCase("en-US", "\u20AC5", 5)]
    [TestCase("ja-JP", "5 \u20AC", 5)]
    [TestCase("en-US", "\u00A35", null)]
    [TestCase("en-GB", "\u00A35", 5)]
    [TestCase("en-US", "$5.", 5)]
    [TestCase("en-US", "$1 $", null)]
    [TestCase("cs-CZ", "5 K\u010D", 5)]
    [TestCase("cs-CZ", "1\u00A0234\u00A0K\u010D", 1234)]
    [TestCase("cs-CZ", "1\u00A0234\u00A0", 1234)]
    [TestCase("cs-CZ", "5\u00A0%", 0.05)]
    [TestCase("en-US", "1/2/35", 12786)]
    [TestCase("en-US", "1-2-35", 12786)]
    [TestCase("en-US", "1/2/29", 47120)]
    [TestCase("en-US", "1-jan-35", 12785)]
    [TestCase("en-US", "1-jan-35 10:30", 12785.4375)]
    [TestCase("en-US", "1-jan-35 6 PM", 12785.75)]
    [TestCase("en-US", "1/2/2035", 49311)]
    [TestCase("en-US", "1-jan-2035 10:30", 49310.4375)]
    [TestCase("de-DE", "1.2.35", 12816)]
    [TestCase("vi-VN", "th\u00E1ng 3-35", 12844)]
    [TestCase("vi-VN", "5 th\u00E1ng 3", 46086)]
    [TestCase("vi-VN", "th\u00E1ng 3 15", 42064)]
    [TestCase("vi-VN", "th\u00E1ng 12 15", 42339)]
    [TestCase("vi-VN", "th\u00E1ng 13", null)]
    [TestCase("vi-VN", "th\u00E1ng 3", null)]
    [TestCase("vi-VN", "5-th\u00E1ng 3-2020", 43895)]
    [TestCase("pt-BR", "mar. 15", 42064)]
    [TestCase("pt-BR", "mar 15", 42064)]
    [TestCase("pt-BR", "15 mar.", 46096)]
    [TestCase("pt-BR", "15 mar. 2020", 43905)]
    [TestCase("pt-BR", "15-mar.-20 6 PM", 43905.75)]
    [TestCase("fr-FR", "janv. 15", 42005)]
    [TestCase("fr-FR", "mars 15", 42064)]
    [TestCase("hu-HU", "m\u00E1rc.-20", 46101)]
    [TestCase("ko-KR", "3\uC6D4 15", 46096)]
    [TestCase("ko-KR", "3\uC6D4-2020", 43891)]
    [TestCase("zh-CN", "\u4E09\u6708 15", 46096)]
    [TestCase("hi-IN", "\u092E\u093E\u0930\u094D\u091A 15", 42064)]
    [TestCase("ca-ES", "15 de mar\u00E7", 46096)]
    [TestCase("dz-BT", "1-2", 46024)]
    [TestCase("dz-BT", "15-\u0F23", 46096)]
    [TestCase("en-GB", "Mar 15", 42064)]
    [TestCase("en-US", "Mar 15", 46096)]
    [TestCase("en-US", "Mar-20", 46101)]
    [TestCase("en-US", "Mar. 15", null)]
    [TestCase("ar-SY", "5 \u0643\u0627\u0646\u0648\u0646 2020", null)]
    [TestCase("fr-FR", "5 jui 2020", null)]
    [TestCase("fr-FR", "5 juil 2020", 44017)]
    [TestCase("fr-FR", "5 juin 2020", 43987)]
    public void Text_has_the_value_of_the_culture(string culture, string text, double? expected)
    {
        AssertValue(text, CultureInfo.GetCultureInfo(culture), expected);
    }

    [TestCase("1900/02/29", false, 60)]
    [TestCase("1900/02/29", true, null)]
    [TestCase("1904/01/02", true, 1)]
    [TestCase("1/2", true, 44562)]
    public void Date_text_uses_the_date_system(string text, bool use1904DateSystem, double? expected)
    {
        AssertValue(text, CreateSouthAfrica(), expected, use1904DateSystem);
    }

    // Each sign, parenthesis and currency can be in the text one time.
    [TestCase("--5", null)]
    [TestCase("--1 1/2", null)]
    [TestCase("-+1 1/2", null)]
    [TestCase("(-1 1/2)", null)]
    [TestCase("(1 1/2)", -1.5)]
    [TestCase("$$5", null)]
    [TestCase("$ $5", null)]
    [TestCase("\u20AC$5", null)]
    [TestCase("$-$5", null)]
    [TestCase("%%5", null)]
    [TestCase("$.5", 0.5)]
    // Excel accepts only spaces around a number.
    [TestCase(" 5 ", 5)]
    [TestCase("5\n", null)]
    [TestCase("\t5", null)]
    [TestCase("\r5\r", null)]
    [TestCase("5%\n", null)]
    [TestCase("\t$5\r\n", null)]
    [TestCase("1 1/2\n", null)]
    public void Parts_of_a_number_text_have_the_rules_of_a_number(string text, double? expected)
    {
        AssertValue(text, CultureInfo.GetCultureInfo("en-US"), expected);
    }

    [Test]
    [SetCulture("en-US")]
    public void Functions_operators_and_criteria_read_the_same_texts()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = new DateTime(2020, 3, 1);
        ws.Cell("A2").Value = "3/2020";
        ws.Cell("A3").Value = "2020";
        Assert.AreEqual(43891, ws.Evaluate("\"3/2020\"+0"));
        Assert.AreEqual(43891, ws.Evaluate("VALUE(\"3/2020\")"));
        Assert.AreEqual(43891, ws.Evaluate("DATEVALUE(\"3/2020\")"));
        Assert.AreEqual(2, ws.Evaluate("COUNTIF(A1:A3,\"3/2020\")"));
        Assert.AreEqual(0.1, ws.Evaluate("ABS(\"( 10 % )\")"));
    }

    internal static CultureInfo CreateSouthAfrica()
    {
        // The separators of Windows. The data of .NET can have other ones.
        var culture = (CultureInfo)CultureInfo.GetCultureInfo("en-ZA").Clone();
        culture.NumberFormat.NumberDecimalSeparator = culture.NumberFormat.CurrencyDecimalSeparator = ".";
        culture.NumberFormat.NumberGroupSeparator = culture.NumberFormat.CurrencyGroupSeparator = " ";
        culture.DateTimeFormat.ShortDatePattern = "yyyy/MM/dd";
        return culture;
    }

    [TestCase("5 F\u00A0CFA", 5)]
    [TestCase("5 F CFA", 5)]
    [TestCase("5 FCFA", null)]
    public void Space_in_the_symbol_of_a_currency_can_be_a_usual_space(string text, double? expected)
    {
        var culture = (CultureInfo)CultureInfo.GetCultureInfo("fr-FR").Clone();
        culture.NumberFormat.CurrencySymbol = "F\u00A0CFA";

        AssertValue(text, culture, expected);
    }

    // The Arabic percent sign, and the ASCII sign with a mark for the direction of the text.
    [TestCase("\u066A\u061C", "5%", 0.05)]
    [TestCase("\u066A\u061C", "%5", 0.05)]
    [TestCase("\u066A\u061C", "(5 %)", -0.05)]
    [TestCase("\u066A\u061C", "5\u066A\u061C", 0.05)]
    [TestCase("\u066A\u061C", "5%%", null)]
    [TestCase("\u200E%\u200E", "5%", 0.05)]
    [TestCase("\u200E%\u200E", "5\u200E%\u200E", 0.05)]
    public void Percent_sign_of_ASCII_is_valid_in_each_culture(string percentSymbol, string text, double? expected)
    {
        var culture = (CultureInfo)CultureInfo.GetCultureInfo("en-US").Clone();
        culture.NumberFormat.PercentSymbol = percentSymbol;

        AssertValue(text, culture, expected);
    }

    // The separators of .NET for Austria, for Switzerland in French and for Germany in English. The group separator is first.
    [TestCase("\u00A0,", ".,", "1.234,5", 1234.5)]
    [TestCase("\u00A0,", ".,", "1\u00A0234,5", 1234.5)]
    [TestCase("\u00A0,", ".,", "\u20AC 1.234,5", 1234.5)]
    [TestCase("\u00A0,", ".,", "1.2.2020", 43862)]
    [TestCase("\u00A0,", "\u00A0.", "5.50", 5.5)]
    [TestCase("\u00A0,", "\u00A0.", "5,50", 5.5)]
    [TestCase("\u00A0,", "\u00A0.", "5.50%", 0.055)]
    [TestCase(".,", ",.", "\u20AC1,234.50", 1234.5)]
    [TestCase(".,", ",.", "\u20AC1.234,50", 1234.5)]
    [TestCase(".,", ",.", "1,234.50", 1234.5)]
    [TestCase(".,", ",.", "1.234,50", 1234.5)]
    [TestCase(".,", ",.", "1,234", 1.234)]
    public void Number_can_have_the_separators_of_a_currency(string numberSeparators, string currencySeparators, string text, double? expected)
    {
        var culture = (CultureInfo)CultureInfo.GetCultureInfo("de-DE").Clone();
        culture.NumberFormat.NumberGroupSeparator = numberSeparators[..1];
        culture.NumberFormat.NumberDecimalSeparator = numberSeparators[1..];
        culture.NumberFormat.CurrencyGroupSeparator = currencySeparators[..1];
        culture.NumberFormat.CurrencyDecimalSeparator = currencySeparators[1..];

        AssertValue(text, culture, expected);
    }

    [TestCase("10-15-35", 13072)]
    [TestCase("10 - 15 - 35", 13072)]
    [TestCase("10 - 15 - 20", 44119)]
    [SetCulture("en-US")]
    public void Year_with_two_digits_has_the_same_century_for_a_date_with_spaces(string text, double expected)
    {
        Assert.AreEqual(expected, XLWorkbook.EvaluateExpr($"VALUE(\"{text}\")"));
        Assert.AreEqual(expected, XLWorkbook.EvaluateExpr($"DATEVALUE(\"{text}\")"));
    }

    private static void AssertValue(string text, CultureInfo culture, double? expected, bool use1904DateSystem = false)
    {
        var clock = new FixedClock();
        var actual = ScalarValue.TextToNumber(text, culture, clock, use1904DateSystem);
        double? number = actual.TryPickT0(out var value, out _) ? value : null;
        if (expected is null)
            Assert.IsNull(number);
        else
            Assert.That(number, Is.EqualTo(expected).Within(1E-15).Percent);
    }

    private sealed class FixedClock : TimeProvider
    {
        public override TimeZoneInfo LocalTimeZone => TimeZoneInfo.Utc;

        public override DateTimeOffset GetUtcNow() => new(2026, 12, 23, 0, 0, 0, TimeSpan.Zero);
    }
}
