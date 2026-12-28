using System;
using System.Globalization;
using ClosedXML.Excel;
using ClosedXML.Excel.CalcEngine;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

/// <summary>
/// Texts of numbers, dates and times that depend on the language. The results are from recorded results of Excel. The clock has the
/// year 2026.
/// </summary>
[TestFixture]
[Issue("340")]
public class LocalNumberTextTests
{
    // Chinese, Japanese and Korean accept the full-width characters.
    [TestCase("２０２４", 2024)]
    [TestCase("２.５", 2.5)]
    [TestCase("２５％", 0.25)]
    [TestCase("－23", -23)]
    [TestCase("＋23", 23)]
    [TestCase("　23　", 23)]
    [TestCase("1.5Ｅ３", 1500)]
    [TestCase("＄５", 5)]
    [TestCase("1，2345", 12345)]
    [TestCase("1，5", null)]
    [TestCase("1　2", null)]
    [TestCase("８:３０", 8.5 / 24)]
    [TestCase("２０２４-４-１", 45383)]
    [TestCase("２０２６／１／１　１：３０", 46023.0625)]
    [TestCase("Ｊａｎ １, ２０２６", 46023)]
    [TestCase("１：３０　ＰＭ", 0.5625)]
    [TestCase("１／２", 46024)]
    public void Full_width_characters_are_a_number_in_east_asian_languages(string text, double? expected)
    {
        foreach (var culture in new[] { "ja-JP", "ko-KR", "zh-CN", "zh-TW" })
            AssertValue(text, culture, expected);

        AssertValue(text, "en-US", null);
        AssertValue(text, "de-DE", null);
    }

    // The digits of these scripts are the same in each language.
    [TestCase("\u0661\u0662\u0663", 123)]
    [TestCase("\u0E51\u0E52\u0E53", 123)]
    [TestCase("\u1369\u1369", 11)]
    [TestCase("\u07C1\u07C2\u07C3", null)]
    // Excel ignores a full-width space at the end of a time. A space at the start is not possible for a date.
    [TestCase("13:30　", 13.5 / 24)]
    [TestCase("1 ＰＭ", 13 / 24d)]
    [TestCase("　2024-03-15　", null)]
    [TestCase("　1/2", null)]
    [TestCase("2026/1/1\t1:30", null)]
    // An hour of four digits can have a zero at the start.
    [TestCase("0100:0", 100 / 24d)]
    [TestCase("001:30", null)]
    // A hyphen can be after a time.
    [TestCase("1:30-", 0.0625)]
    [TestCase("1:30 -", 0.0625)]
    [TestCase("2026/1/1 1:30-", 46023.0625)]
    [TestCase("1:30-5-5", 46147.0625)]
    [TestCase("1:30--", null)]
    // Text after the hyphen must be a date. These texts do not have a recorded result, except the first one.
    [TestCase("-1:30", null)]
    [TestCase("1:-5", null)]
    [TestCase("1:30:-15", null)]
    [TestCase("1:30-PM", null)]
    [TestCase("1:30-.5", null)]
    [TestCase("1:30-5", null)]
    public void Text_has_the_same_value_in_each_language(string text, double? expected)
    {
        foreach (var culture in new[] { "en-US", "de-DE", "fr-FR", "ja-JP", "zh-CN" })
            AssertValue(text, culture, expected);
    }

    // The languages with the year at the start and Thai also have the English names of the months.
    [TestCase("ja-JP", "15 March 2024", 45366)]
    [TestCase("ko-KR", "1-Jan-24", 45292)]
    [TestCase("zh-CN", "January 1, 2024", 45292)]
    [TestCase("zh-TW", "Jan1, 2026", 46023)]
    [TestCase("ja-JP", "Jan 1 2026", null)]
    [TestCase("ja-JP", "2 Jan, 2026", null)]
    [TestCase("ja-JP", "Sept 1", 46266)]
    [TestCase("ja-JP", "Jan 32", 11689)]
    [TestCase("ja-JP", "1:30 Aug 1", 46235.0625)]
    [TestCase("ja-JP", "Jan 1 1:30 PM", 46023.5625)]
    [TestCase("th-TH", "15 March 2024", 45366)]
    [TestCase("th-TH", "Jan 1", 36892)]
    [TestCase("th-TH", "Sept 1", null)]
    [TestCase("en-US", "2 Jan, 2026", null)]
    [TestCase("en-US", "Jan 1 2026", null)]
    // The dollar is a symbol of a currency in the languages of East Asia.
    [TestCase("ja-JP", "$1,234.56", 1234.56)]
    [TestCase("ko-KR", "(US$1)", -1)]
    [TestCase("ja-JP", "US$1", 1)]
    [TestCase("zh-CN", "US$1", 1)]
    [TestCase("zh-TW", "NT$1", 1)]
    [TestCase("zh-CN", "NT$1", null)]
    [TestCase("ko-KR", "￦1", 1)]
    [TestCase("ja-JP", "￥1", 1)]
    [TestCase("en-US", "US$1", null)]
    // The words of a time and a date.
    [TestCase("ja-JP", "8時30分", 8.5 / 24)]
    [TestCase("zh-TW", "8時30分15秒", 30615 / 86400d)]
    [TestCase("zh-Hant-HK", "12時00分", 0.5)]
    [TestCase("zh-CN", "12時00分", null)]
    [TestCase("ja-JP", "24時00分", null)]
    [TestCase("ja-JP", "8時70分", null)]
    [TestCase("ko-KR", "1시 30분", 0.0625)]
    [TestCase("ko-KR", "22:30:15.5", null)] // A date can have points, so a time can't
    [TestCase("ko-KR", "1시 30분 15초", 5415 / 86400d)]
    [TestCase("ko-KR", "1시30분", null)]
    [TestCase("ja-JP", "1月2日", 46024)]
    [TestCase("zh-CN", "1月2日", 46024)]
    [TestCase("ja-JP", "12月31日", 46387)]
    [TestCase("ja-JP", "2月30日", null)]
    [TestCase("ja-JP", "13月2日", null)]
    [TestCase("ja-JP", "32月1日", null)]
    [TestCase("zh-CN", "40月5日", null)]
    [TestCase("ja-JP", "２０２４年４月１日", 45383)]
    // The point is a separator of a date in Korean.
    [TestCase("ko-KR", "2024.3.15", 45366)]
    [TestCase("ko-KR", "1.2.3", 36925)]
    // A point can be after PM, if it is a separator of a number or a date.
    [TestCase("de-DE", "6:30 PM.", 18.5 / 24)]
    [TestCase("ru-RU", "6 pm .", 0.75)]
    [TestCase("fr-FR", "6 pm.", null)]
    // Only Korean and the languages with a point as the complete separator accept it in a date.
    [TestCase("sk-SK", "1.5", null)]
    // Excel does not read the Dutch letters for the half of the day.
    [TestCase("nl-NL", "1:30 P.M.", null)]
    [TestCase("nl-NL", "1-1-2026 1:30 p.m.", null)]
    [TestCase("nl-NL", "1:30 p.m. 1-1-2026", null)]
    [TestCase("nl-NL", "1:30 PM", 0.5625)]
    // An hour with the letters of the language does not need minutes.
    [TestCase("es-ES", "1 p. m.", 13 / 24d)]
    [TestCase("es-MX", "6 a.m.", 0.25)]
    // The whole number of a fraction can have a separator of thousands. In French, this is a space.
    [TestCase("en-US", "1,000 1/2", 1000.5)]
    [TestCase("en-US", "1,00 1/2", null)]
    [TestCase("en-US", "1, 1/2", null)]
    [TestCase("fr-FR", "1 1/2", 1.5)]
    [TestCase("fr-FR", "1 100/1", null)]
    public void Text_has_the_value_of_the_language(string culture, string text, double? expected)
    {
        AssertValue(text, culture, expected);
    }

    // The year does not need to be in the era.
    [TestCase("令和6年4月1日", 45383)]
    [TestCase("平成31年4月30日", 43585)]
    [TestCase("平成32年4月30日", 43951)]
    [TestCase("昭和64年1月7日", 32515)]
    [TestCase("大正15年12月25日", 9856)]
    [TestCase("明治45年7月29日", 4594)]
    [TestCase("明治33年1月1日", 1)]
    [TestCase("明治32年12月31日", null)]
    [TestCase("令和0年5月1日", null)]
    [TestCase("R6.4.1", 45383)]
    [TestCase("R8/1/1", 46023)]
    [TestCase("H31.4.30", 43585)]
    [TestCase("S64.1.7", 32515)]
    [TestCase("M45.7.29", 4594)]
    [TestCase("R6.4/1", null)]
    [TestCase("Reiwa 6", null)]
    public void Japanese_era_is_a_date_only_in_japanese(string text, double? expected)
    {
        AssertValue(text, "ja-JP", expected);
        AssertValue(text, "en-US", null);
        AssertValue(text, "zh-CN", null);
    }

    [TestCase("VALUE(\"　1/2/2026\")")]
    [TestCase("VALUE(\"　13:30\")")]
    [TestCase("DATEVALUE(\"　2024-03-15　\")")]
    [SetCulture("en-US")]
    public void Function_does_not_read_a_date_after_a_full_width_space(string formula)
    {
        Assert.AreEqual((XLCellValue)XLError.IncompatibleValue, XLWorkbook.EvaluateExpr(formula));
    }

    [Test]
    public void East_asian_culture_with_the_day_first_accepts_a_comma_after_the_month()
    {
        var culture = (CultureInfo)CultureInfo.GetCultureInfo("zh-HK").Clone();
        culture.DateTimeFormat.ShortDatePattern = "d/M/yyyy";
        AssertValue("2 Jan, 2026", culture, 46024);
    }

    [Test]
    public void Month_and_day_with_characters_do_not_depend_on_the_order_of_the_culture()
    {
        var culture = (CultureInfo)CultureInfo.GetCultureInfo("zh-CN").Clone();
        culture.DateTimeFormat.ShortDatePattern = "d/M/yyyy";
        AssertValue("1月2日", culture, 46024);
        AssertValue("1/2", culture, 46054);
    }

    [Test]
    public void Changed_date_pattern_applies_only_to_its_culture()
    {
        var culture = (CultureInfo)CultureInfo.GetCultureInfo("en-US").Clone();
        culture.DateTimeFormat.ShortDatePattern = "yyyy|M|d";
        AssertValue("2026|1|2", culture, 46024);
        AssertValue("2026|1|2", "en-US", null);
    }

    [TestCase("nl-NL")]
    [TestCase("de-DE")]
    public void Culture_without_text_for_am_and_pm_has_dates_and_times(string cultureName)
    {
        var culture = (CultureInfo)CultureInfo.GetCultureInfo(cultureName).Clone();
        culture.DateTimeFormat.AMDesignator = "";
        culture.DateTimeFormat.PMDesignator = "";
        AssertValue("2026-01-01", culture, 46023);
        AssertValue("1:30", culture, 0.0625);
        AssertValue("1:30 PM", culture, 0.5625);
        AssertValue("2026-01-01 5", culture, null);
        AssertValue("2026-01-01 1:30", culture, 46023.0625);
        AssertValue("2026-01-01 1:30:00", culture, 46023.0625);
        AssertValue("2026-01-01 1:30 PM", culture, 46023.5625);
        AssertValue("1-Jan-2026 1:30", culture, 46023.0625);
        Assert.IsFalse(ScalarValue.ToSerialDateTime("5", culture, new FixedClock(), use1904DateSystem: false, out _));
    }

    [TestCase("VALUE(\"１\")")]
    [TestCase("VALUE(\"፩.፩\")")]
    [TestCase("DATEVALUE(\"2026/1/1　1:30\")")]
    [SetCulture("en-US")]
    public void Result_with_characters_of_a_different_language_depends_on_the_locale(string formula)
    {
        using var wb = new XLWorkbook();
        wb.AddWorksheet().Cell("A1").FormulaA1 = $"IFERROR({formula},0)";
        var records = new System.Collections.Generic.List<XLCalculationRecord>();
        wb.RecalculateAllFormulas(new System.Collections.Generic.List<IXLCell>(), records);
        Assert.IsTrue(records.Exists(x => x.Kind == XLCalculationRecordKind.LocaleOperation));
    }

    private static void AssertValue(string text, string cultureName, double? expected)
    {
        AssertValue(text, CultureInfo.GetCultureInfo(cultureName), expected);
    }

    private static void AssertValue(string text, CultureInfo culture, double? expected)
    {
        var result = ScalarValue.TextToNumber(text, culture, new FixedClock(), use1904DateSystem: false);
        var hasNumber = result.TryPickT0(out var number, out _);
        Assert.AreEqual(expected is not null, hasNumber, $"{culture.Name}: '{text}' is {number}");
        Assert.AreEqual(expected ?? 0, number, 1e-9, $"{culture.Name}: '{text}'");
    }

    private sealed class FixedClock : TimeProvider
    {
        public override DateTimeOffset GetUtcNow() => new(2026, 7, 7, 12, 0, 0, TimeSpan.Zero);
    }
}
