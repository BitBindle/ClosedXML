using System;
using System.Globalization;
using ClosedXML.Excel;
using ClosedXML.Excel.CalcEngine;
using ClosedXML.Excel.CalcEngine.Functions;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

[TestFixture]
[SetCulture("en-US")]
[Issue("340")]
public class TextRuleTests
{
    private const double Tolerance = 1e-10;

    // An hour without minutes needs a space before the letters. AM and PM have the hours 0 to 12.
    [TestCase("6 PM", 0.75)]
    [TestCase("0 PM", 0.5)]
    [TestCase("12 AM", 0)]
    [TestCase("12 PM", 0.5)]
    [TestCase("6 P", 0.75)]
    [TestCase(" 4 pm ", 16 / 24d)]
    [TestCase("6 pm.", 0.75)]
    [TestCase("6 pm .", 0.75)]
    [TestCase("1:30 PM.", 13.5 / 24)]
    [TestCase("18 PM", null)]
    [TestCase("6PM", null)]
    [TestCase("1:30PM", null)]
    [TestCase("7/7/2026 1:30PM", null)]
    [TestCase("7/7/2026 1:30:10PM", null)]
    [TestCase("15-Jan-2011 1:30PM", null)]
    [TestCase("6 pmx", null)]
    [TestCase("6 p.m.", null)]
    [TestCase("PM", null)]
    // A date and a time have a space between them. An hour of 24 or more is in the next day.
    [TestCase("2026/7/7 6 PM", 46210.75)]
    [TestCase("6 PM 2026/7/7", 46210.75)]
    [TestCase("1:30 2026/7/7", 46210.0625)]
    [TestCase("2026/7/7  1:30", 46210.0625)]
    [TestCase("2026-01-01 24:00:00", 46024)]
    [TestCase("9999-12-31 24:00:00", null)]
    [TestCase("2026-01-01 25:30:00", 46024.0625)]
    [TestCase("2026/1/1 1:30:60", null)]
    [TestCase("2026/1/1 1:60", null)]
    [TestCase("2026/1/1 2026/1/1", null)]
    [TestCase("1:30 1:30", null)]
    [TestCase("2026/1/1 1:30 2:30", null)]
    [TestCase("2:30 2026/1/1 1:30", null)]
    [TestCase("2026/1/1 0:00 2:30", null)]
    [TestCase("1-Jan-2026 1:30 2:30", null)]
    [TestCase("6 PM 1-Jan-2026 1:30 PM", null)]
    [TestCase("6 PM 1-Jan-2026", 46023.75)]
    // The digits of a time can be more than an integer has.
    [TestCase("42949672960:00", null)]
    [TestCase("1:30.99999999999999", 91 / 86400d)]
    // Excel has a limit for the exponent, and a very small number is zero.
    [TestCase("9.99e307", 9.99e307)]
    [TestCase("1e308", null)]
    [TestCase("-1000e305", null)]
    [TestCase("1e-309", 0)]
    [TestCase("10e-310", 0)]
    [TestCase("1e-310", null)]
    [TestCase("0e308", 0)]
    [TestCase("0e-308", 0)]
    [TestCase("0e309", null)]
    [TestCase("0E-309", null)]
    [TestCase("0.0e309", 0)]
    [TestCase("0.1e-999", null)]
    [TestCase("1e-999", null)]
    [TestCase("1e-99999999999", null)]
    [TestCase("(1e-999)", null)]
    [TestCase("1e-999$", null)]
    [TestCase("(1e-5)", -1E-05)]
    [TestCase("1e-308%", null)]
    [TestCase("-1.5e-9%", -1.5e-11)]
    public void Text_is_number_as_in_Excel(string text, double? expected)
    {
        AssertValue(text, "en-US", expected);
    }

    // Excel keeps 15 digits and does not round the last one.
    [TestCase("9999999999999999", 9999999999999990)]
    [TestCase("0.99999999999999999", 0.999999999999999)]
    [TestCase("-1,234,567,890,123,456,789", -1234567890123450000)]
    [TestCase("1234567890123456789e2", 123456789012345000000d)]
    [TestCase("0.0001234567890123456789", 0.000123456789012345)]
    [TestCase("123456789012345", 123456789012345)]
    [TestCase("12345678901234500000", 12345678901234500000)]
    public void Text_has_15_digits(string text, double expected)
    {
        using var wb = new XLWorkbook();
        Assert.AreEqual(expected, wb.Evaluate($"VALUE(\"{text}\")"));
        Assert.AreEqual(expected, wb.Evaluate($"NUMBERVALUE(\"{text}\")"));
        Assert.AreEqual(expected, wb.Evaluate($"\"{text}\"*1"));
    }

    [Test]
    public void Percent_in_parentheses_has_15_digits()
    {
        using var wb = new XLWorkbook();
        Assert.AreEqual(-99999999999999.9, wb.Evaluate("VALUE(\"(9999999999999999%)\")"));
    }

    [Test]
    public void Text_longer_than_255_characters_is_not_number()
    {
        using var wb = new XLWorkbook();
        Assert.AreEqual(1, wb.Evaluate("VALUE(REPT(\" \",254)&\"1\")"));
        Assert.AreEqual(XLError.IncompatibleValue, wb.Evaluate("VALUE(REPT(\" \",255)&\"1\")"));
        Assert.AreEqual(XLError.IncompatibleValue, wb.Evaluate("(REPT(\" \",255)&\"1\")+1"));
        Assert.AreEqual(XLError.IncompatibleValue, wb.Evaluate("TIMEVALUE(\"1:30\"&REPT(\" \",252))"));
        AssertValue("\u20AC1" + new string(' ', 253), "de-CH", 1);
        AssertValue("\u20AC1" + new string(' ', 254), "de-CH", null);
        Assert.AreEqual(1d / 16, wb.Evaluate("TIMEVALUE(\"1:30\"&REPT(\" \",251))"));
        Assert.AreEqual(XLError.IncompatibleValue, wb.Evaluate("DATEVALUE(\"2026-01-01\"&REPT(\" \",246))"));
        Assert.AreEqual(XLError.IncompatibleValue, wb.Evaluate("DATEVALUE(\"1/1/2026\"&REPT(\" \",250))"));
        Assert.AreEqual(XLError.IncompatibleValue, wb.Evaluate("DATEVALUE(\"January 2026\"&REPT(\" \",250))"));
        Assert.AreEqual(XLError.IncompatibleValue, wb.Evaluate("VALUE(\"January 2026\"&REPT(\" \",250))"));
        Assert.AreEqual(XLError.IncompatibleValue, wb.Evaluate("VALUE(\"(5%)\"&REPT(\" \",252))"));
        Assert.AreEqual(46023, wb.Evaluate("DATEVALUE(\"1/1/2026\"&REPT(\" \",247))"));
        Assert.AreEqual(XLError.IncompatibleValue, wb.Evaluate("NUMBERVALUE(\"1:30\"&REPT(\" \",252))"));
        Assert.AreEqual(XLError.IncompatibleValue, wb.Evaluate("NUMBERVALUE(REPT(\" \",255)&\"1\")"));
    }

    [Test]
    public void Criterion_longer_than_255_characters_is_value_error()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = 1;
        ws.Cell("B1").FormulaA1 = "COUNTIF(A1,REPT(\" \",254)&\"1\")";
        ws.Cell("B2").FormulaA1 = "COUNTIF(A1,REPT(\" \",255)&\"1\")";
        Assert.AreEqual(1, ws.Cell("B1").Value);
        Assert.AreEqual(XLError.IncompatibleValue, ws.Cell("B2").Value);
    }

    [Test]
    public void Combination_of_parts_has_value_only_if_the_model_accepts_it()
    {
        // The model knows the kind and the value of each part, so it does not parse a text.
        var dates = new (string Text, double Value)[] { ("2026/7/7", 46210), ("2026-01-01", 46023), ("1/2/2006", 38719), ("15-Jan-2011", 40558), ("22-May-11", 40685), ("Aug 1, 2026", 46235) };
        var times = new (string Text, double Value)[] { ("1:30", 1.5 / 24), ("0:00", 0), ("13:05:10", 47110 / 86400d), ("6 PM", 0.75), ("12 am", 0), ("1:30 PM", 13.5 / 24), ("1:30:15 AM", 5415 / 86400d), ("25:30", 25.5 / 24), ("24:00:00", 1) };
        var numbers = new (string Text, double Value)[] { ("5", 5), ("1,234.5", 1234.5), ("$5", 5), ("7\u20AC", 7), ("50%", 0.5), ("%5", 0.05), ("-3", -3), ("(4)", -4), ("2e2", 200) };
        var parts = new[] { ('d', dates), ('t', times), ('n', numbers) };
        var random = new Random(340);
        var accepted = 0;
        for (var i = 0; i < 20_000; i++)
        {
            var count = random.Next(1, 4);
            var kinds = string.Empty;
            var text = string.Empty;
            var value = 0d;
            var hasDate = false;
            var previousText = string.Empty;
            for (var j = 0; j < count; j++)
            {
                var (kind, items) = parts[random.Next(parts.Length)];
                var item = items[random.Next(items.Length)];
                kinds += kind;
                value += item.Value;
                hasDate |= item.Text == "-3" && (previousText == "5" || (previousText == "-3" && kinds == "tnn"));
                previousText = item.Text;
                text += (j > 0 ? new string(' ', random.Next(1, 4)) : string.Empty) + item.Text;
            }

            // A date or a time can't have a sign, a currency or a percent.
            var hasSymbol = kinds != "n" && random.Next(4) == 0;
            if (hasSymbol)
                text = random.Next(6) switch { 0 => "$" + text, 1 => text + "$", 2 => text + "%", 3 => "%" + text, 4 => "-" + text, _ => $"({text})" };

            // Two numbers can be a date, e.g. "5 -3", also with a time. A hyphen can be after a time, e.g. "1:30 -3 -3". The value depends on the year of the clock.
            if (hasDate && !hasSymbol && kinds is "nn" or "nnt" or "tnn")
                continue;

            double? expected = !hasSymbol && kinds is ("d" or "t" or "n" or "dt" or "td") ? value : null;
            accepted += expected is null ? 0 : 1;
            AssertValue(text + new string(' ', random.Next(3)), "en-US", expected);
        }

        Assert.That(accepted, Is.InRange(5_000, 15_000));
    }

    // Japanese has both widths of the symbol. .NET has the half-width symbol for Chinese.
    [TestCase("zh-CN", "\u00A51234", 1234)]
    [TestCase("ja-JP", "\u00A51,234,567", 1234567)]
    [TestCase("ja-JP", "\uFFE51,234,567", 1234567)]
    [TestCase("ja-JP", "-\u00A51234", -1234)]
    [TestCase("ja-JP", "(\u00A51234)", -1234)]
    [TestCase("ja-JP", "\u00A51%", null)]
    [TestCase("en-US", "\u00A51,234,567", null)]
    [TestCase("de-DE", "\u00A51234", null)]
    public void Yen_symbol_has_two_widths_in_Japanese(string culture, string text, double? expected)
    {
        AssertValue(text, culture, expected);
    }

    // Excel accepts the euro in each culture.
    [TestCase("en-US", "\u20AC1,234.5", 1234.5)]
    [TestCase("en-US", "12\u20AC", 12)]
    [TestCase("ja-JP", "\u20AC23", 23)]
    [TestCase("de-DE", "23 \u20AC", 23)]
    [TestCase("en-US", "$\u20AC23", null)]
    [TestCase("de-CH", "\u20AC23", 23)]
    [TestCase("en-US", "\u00A323", null)]
    public void Euro_is_symbol_of_each_culture(string culture, string text, double? expected)
    {
        AssertValue(text, culture, expected);
    }

    // The names of AM and PM have the letters of the language or the English letters.
    [TestCase("de-DE", "1:30 PM,", 13.5 / 24)]
    [TestCase("de-DE", "1:30 PM.", 13.5 / 24)]
    [TestCase("de-DE", "6 PM", 0.75)]
    [TestCase("ja-JP", "6:30 \u5348\u5F8C", 18.5 / 24)]
    [TestCase("nl-NL", "6 p.m.", null)]
    public void Time_uses_letters_of_language(string culture, string text, double? expected)
    {
        AssertValue(text, culture, expected);
    }

    [TestCase("DATEVALUE(\"2026-01-01 24:00:00\")", 46024)]
    [TestCase("DATEVALUE(\"6 PM 2026/7/7\")", 46210)]
    [TestCase("TIMEVALUE(\"2026/7/7 6 PM\")", 0.75)]
    [TestCase("HOUR(\"6 PM\")", 18)]
    [TestCase("DECIMAL(\"0x1F\",16)", 31)]
    [TestCase("DECIMAL(\" 0X1f\",16.5)", 31)]
    [TestCase("DECIMAL(\"0x1F\",36)", 42819)]
    [TestCase("NUMBERVALUE(\"\")", 0)]
    [TestCase("NUMBERVALUE(\"   \")", 0)]
    [TestCase("NUMBERVALUE(\"%\")", 0)]
    [TestCase("NUMBERVALUE(\",,\")", 0)]
    [TestCase("NUMBERVALUE(\"%5%%\")", 5e-6)]
    [TestCase("NUMBERVALUE(\"(5%)\")", -0.05)]
    [TestCase("NUMBERVALUE(\"1:30%\")", 0.000625)]
    [TestCase("NUMBERVALUE(\"1,:30\")", 0.0625)]
    [TestCase("NUMBERVALUE(\"2024-03-15\")", 45366)]
    [TestCase("NUMBERVALUE(\"3,14\",\",\")", 3.14)]
    [TestCase("NUMBERVALUE(\"1.234.567,5\",\",\")", 1234567.5)]
    [TestCase("NUMBERVALUE(\".5\")", 0.5)]
    [TestCase("NUMBERVALUE(\"1 2\t3\")", 123)]
    public void Function_reads_number_in_text(string formula, double expected)
    {
        using var wb = new XLWorkbook();
        Assert.That((double)wb.Evaluate(formula), Is.EqualTo(expected).Within(1e-13));
    }

    [TestCase("NUMBERVALUE(\"%%5\")")]
    [TestCase("NUMBERVALUE(\"1:30 PM\")")]
    [TestCase("NUMBERVALUE(\"1\u00A0234\")")]
    [TestCase("NUMBERVALUE(\"1\u3000234\")")]
    [TestCase("NUMBERVALUE(\"1E999\")")]
    [TestCase("TIMEVALUE(\"1:30PM\")")]
    [TestCase("VALUE(\"1:30:10PM\")")]
    [TestCase("FIXED(1E+250,0)")]
    [TestCase("DOLLAR(1E+250,0)")]
    [TestCase("FIXED(-1E+254,0,TRUE)")]
    [TestCase("TEXT(1E+250,\"#,##0\")")]
    [TestCase("TEXT(1E+255,\"0\")")]
    [TestCase("TEXT(\"abc\",\"text is @\")")]
    [TestCase("TEXT(1,\"0.\"&REPT(\"0\",128))")]
    public void Function_gives_error_for_text(string formula)
    {
        using var wb = new XLWorkbook();
        Assert.AreEqual(XLError.IncompatibleValue, wb.Evaluate(formula));
    }

    // The other digits of a number are zeros.
    [TestCase("FIXED(1E+60,0,TRUE)", "1000000000000000000000000000000000000000000000000000000000000")]
    [TestCase("LEN(FIXED(1E+254,0,TRUE))", "255")]
    [TestCase("DOLLAR(-1E+30,0)", "($1,000,000,000,000,000,000,000,000,000,000)")]
    [TestCase("DOLLAR(1.25E+20,1)", "$125,000,000,000,000,000,000.0")]
    [TestCase("FIXED(-1.5E-20,22)", "-0.0000000000000000000150")]
    [TestCase("FIXED(1234.5,20)", "1,234.50000000000000000000")]
    [TestCase("LEN(TEXT(1E+254,\"0\"))", "255")]
    [TestCase("TEXT(1E+60,\"0\")", "1000000000000000000000000000000000000000000000000000000000000")]
    [TestCase("TEXT(-1E+60,\"\"\"x1 \"\"0\"\" m2\"\"\")", "-x1 1000000000000000000000000000000000000000000000000000000000000 m2")]
    [TestCase("TEXT(2^70,\"#,##0.0\")", "1,180,591,620,717,410,000,000.0")]
    [TestCase("TEXT(1E+21-131072,\"0\")", "1000000000000000000000")]
    [TestCase("TEXT(1E+21,\"0%\")", "100000000000000000000000%")]
    public void Function_writes_number_with_15_digits(string formula, string expected)
    {
        using var wb = new XLWorkbook();
        Assert.AreEqual(expected, wb.Evaluate(formula).ToString(CultureInfo.InvariantCulture));
    }

    [Test]
    public void Currency_symbol_can_have_decimal_separator()
    {
        var culture = (CultureInfo)CultureInfo.GetCultureInfo("en-US").Clone();
        culture.NumberFormat.CurrencySymbol = "Rs.";
        CultureInfo.CurrentCulture = culture;
        using var wb = new XLWorkbook();
        Assert.AreEqual("Rs.0.0000000000000000000015", wb.Evaluate("DOLLAR(1.5E-21,22)"));
    }

    // A letter without a meaning and a character outside of ASCII are a part of the text.
    [TestCase(123, "0\u5186", "123\u5186")]
    [TestCase(45366, "yyyy\u5E74m\u6708d\u65E5", "2024\u5E743\u670815\u65E5")]
    [TestCase(1234.5, "x0.0", "x1234.5")]
    [TestCase(1234.5, "t", "t")]
    [TestCase(-1234.5, "r", "-r")]
    [TestCase(0.25, "u:mm", "u:01")]
    [TestCase(-5, "\"items\"", "-items")]
    [TestCase(-5, "0;x", "x")]
    [TestCase(45292, "g", "")]
    [TestCase(45292, "ggg", "")]
    [TestCase(45292, "gggg;0", "")]
    [TestCase(42, "*-", "")]
    [TestCase(-5, "*-", "-")]
    [TestCase(5, "aa", "aa")]
    [TestCase(1234.5, "\uFF03\uFF0C\uFF03\uFF03\uFF10\uFF0E\uFF10\uFF10", "1,234.50")]
    [TestCase(45366, "\uFF59\uFF59\uFF0F\uFF4D", "24\uFF0F3")]
    [TestCase(5, "\\x0\\n", "x5n")]
    [TestCase(5, "0_n", "5 ")]
    // In most languages, aaa is the name of the day. The era of a year is only in Japanese.
    [TestCase(45383, "yyyy/m/d (aaa)", "2024/4/1 (Mon)")]
    [TestCase(45383, "aaaa", "Monday")]
    [TestCase(45383, "ggge\u5E74m\u6708d\u65E5", "2024\u5E744\u67081\u65E5")]
    // The function does not repeat the character after * to the width of a cell.
    [TestCase(42, "#,##0*-", "42")]
    [TestCase(42, "* 0", "42")]
    [TestCase(42, "0*\U0001F600", "42")]
    [TestCase(42, "0_\U0001F600", "42 ")]
    [TestCase(42, "0\\\U0001F600", "42\U0001F600")]
    // Excel shows the numerator of the format if the value has a fraction.
    [TestCase(1.5, "0 1/8", "1 1/8")]
    [TestCase(1.005, "0 1/8", "1")]
    [TestCase(0.5, "0 2/4", "0 2/4")]
    [TestCase(0.5, "# 1/2", " 1/2")]
    [TestCase(0.5, "# 1/#", " 1/2")]
    [TestCase(0.5, "#-1/2", "-1/2")]
    [TestCase(2.9999, "# 1/2", "3")]
    [TestCase(-2.5, "0 12/34", "-2 12/34")]
    [TestCase(-0.5, "0 1/8 x", "-0 1/8 x")]
    [TestCase(0.045, "00 00/00", "00 04/89")]
    // A slash in a text or after a backslash is not the slash of the fraction.
    [TestCase(1.5, "\"a/b \"0 1/8", "a/b 1 1/8")]
    [TestCase(1.5, "\"9/9 \"0 1/8", "9/9 1 1/8")]
    [TestCase(2, "0 1/8\" km/h\"", "2 km/h")]
    [TestCase(1.5, "0 1/8\" km/h\"", "1 1/8 km/h")]
    [TestCase(1.5, "\\/0 1/8\\/", "/1 1/8/")]
    [TestCase(1.5, "[$a/b] 0 1/8", "a/b 1 1/8")]
    [TestCase(1.5, "\"\uE000/\"0 1/8", "\uE000/1 1/8")]
    [TestCase(1E+15, "0 1/8\" km/h\"", "1000000000000000 km/h")]
    [TestCase(-0.5, "\"a/b \"0 1/8", "-a/b 0 1/8")]
    [TestCase(1.5, "\"5\"0 1/8", "51 1/8")]
    [TestCase(0.5, "0 ?/16", "0 8/16")]
    [TestCase(1.5, "[h]/\"24 h\"", "36/24 h")]
    [TestCase(-0.5, " 1/8", "- 1/8")]
    [TestCase(-0.5, "\"a/b\" 1/8", "-a/b 1/8")]
    [TestCase(-5, "\"a/b\"", "-a/b")]
    // Two parts of a date stay two parts, also if the function does not show the character between them.
    [TestCase(45383, "d* dddd", "1Monday")]
    [TestCase(45383, "m*xmmm", "4Apr")]
    [TestCase(45383, "daaa", "1Mon")]
    [TestCase(45383, "aaad", "Mon1")]
    [TestCase(45383, "dgddd", "1Mon")]
    [TestCase(0.75, "h*-hh", "1818")]
    [TestCase(45383.5, "h*x:mm", "12:00")]
    // Excel does not accept these formats.
    [TestCase(5, "n", null)]
    [TestCase(5, "Standard", null)]
    [TestCase(0.5, "h:nn", null)]
    [TestCase(5, "[Rouge]0", null)]
    [TestCase(5, "[Color57]0", null)]
    [TestCase(5, "[DBNum5]0", null)]
    [TestCase(5, "[]0", null)]
    [TestCase(5, "[0", null)]
    [TestCase(5, "/", null)]
    [TestCase(5, "0/", null)]
    [TestCase(5, "x/x;0", null)]
    [TestCase(0.5, "0.0 ?/?", null)]
    [TestCase(5, "0*\u3042", null)]
    [TestCase(5, "0*", null)]
    // Excel shows the English colors and the other kinds of brackets.
    [TestCase(5, "[Red]0.0", "5.0")]
    [TestCase(5, "[Color 5]0", "5")]
    [TestCase(5, "[DBNum1]0", "5")]
    [TestCase(5, "[>1]0;0.0", "5")]
    [TestCase(1.5, "[hh]:mm", "36:00")]
    [TestCase(0.5, "h:mm AM/PM", "12:00 PM")]
    [TestCase(1.5, "# ?/?", "1 1/2")]
    [TestCase(45366, "yyyy/m/d", "2024/3/15")]
    public void Format_has_characters_as_in_Excel(double number, string format, string expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = number;
        ws.Cell("A2").Value = format;
        ws.Cell("A3").FormulaA1 = "TEXT(A1,A2)";
        Assert.AreEqual(expected ?? (XLCellValue)XLError.IncompatibleValue, ws.Cell("A3").Value);
    }

    // A fraction of 0 has no sign.
    [TestCase(-0.001, "0/0", "0/1")]
    [TestCase(0, "-0/0", "-0/1")] // The hyphen is a text of the format.
    [TestCase(-0.001, "-0/0", "-0/1")]
    [TestCase(-0.001, "??/??", " 0/1 ")]
    [TestCase(-0.001, "?/10", "0/10")]
    [TestCase(-0.5, "?/?", "-1/2")]
    // Excel does not show a numerator above 32767 for a fixed denominator.
    [TestCase(4095.875, "?/8", "32767/8")]
    [TestCase(4096, "?/8", null)]
    [TestCase(-32768, "?/1", null)]
    [TestCase(327.68, "?/100", null)]
    [TestCase(16384.5, "?/?", "32769/2")]
    [TestCase(1234.567, "#?/?#", "119753/97")]
    [TestCase(4096, "?/ 8", null)]
    // Only the slash of the fraction has a numerator before it.
    [TestCase(4096, "\"km/h \"?/8", null)]
    [TestCase(0.5, "\"km/h \"?/8", "km/h 4/8")]
    [TestCase(0.5, "\"40000/h \"?/8", "40000/h 4/8")]
    [TestCase(-0.001, "\"km/h \"0/0", "km/h 0/1")]
    [Issue("380")]
    public void Fraction_has_the_sign_and_the_limit_of_Excel(double number, string format, string expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = number;
        ws.Cell("A2").Value = format;

        Assert.AreEqual(expected ?? (XLCellValue)XLError.IncompatibleValue, ws.Evaluate("TEXT(A1,A2)"));
    }

    [TestCase("TEXT(\"abc\",\"@*-\")", "abc")]
    [TestCase("TEXT(\"abc\",\"*x@\")", "abc")]
    [TestCase("TEXT(\"abc\",\"\"\"1/8 \"\"@\")", "1/8 abc")]
    [TestCase("TEXT(\"abc\",\"0 1/8;0;0;@!\")", "abc!")]
    // Excel does not accept a digit in the section of the text.
    [TestCase("TEXT(\"abc\",\"@ 9\")", null)]
    [TestCase("TEXT(\"abc\",\"@ 0\")", null)]
    [TestCase("TEXT(\"abc\",\"@ 1/8\")", null)]
    public void Format_of_text_uses_the_same_rules(string formula, string expected)
    {
        using var wb = new XLWorkbook();
        Assert.AreEqual(expected ?? (XLCellValue)XLError.IncompatibleValue, wb.Evaluate(formula));
    }

    // Excel has the names of the formats and of the colors in its language.
    [TestCase("de-DE", "Standard", "-5")]
    [TestCase("de-DE", "General", null)]
    [TestCase("de-DE", "0;[Rot]0", "5")]
    [TestCase("de-DE", "0;[Red]0", "5")]
    [TestCase("de-DE", "0;[Farbe5]0", "5")]
    [TestCase("de-DE", "0;[Rouge]0", null)]
    [TestCase("ja-JP", "G/\u6A19\u6E96", "-5")]
    [TestCase("ja-JP", "0;[\u8D64]0", "5")]
    [TestCase("ja-JP", "0;[\u6C34\u8272]0", "5")]
    [TestCase("zh-CN", "0;[\u7EA2\u8272]0", "5")]
    [TestCase("zh-CN", "0;[\u7D05\u8272]0", null)]
    [TestCase("zh-TW", "0;[\u7D05\u8272]0", "5")]
    [TestCase("en-US", "0;[Rot]0", null)]
    public void Names_in_format_depend_on_language(string culture, string format, string expected)
    {
        var cultureInfo = CultureInfo.GetCultureInfo(culture);
        Assert.AreEqual(expected, TextFormat.TryCreate(format, cultureInfo)?.Format(-5d, cultureInfo, use1904DateSystem: false));
    }

    // The recorded results of Excel for six regions in the repository DnaCalc/DnaCalc.
    [TestCase("en-US", "TEXT(1234.5,\"#,##0.00\")", "1,234.50")]
    [TestCase("en-US", "TEXT(1234.5,\"0,00\")", "1,235")]
    [TestCase("en-US", "TEXT(1234567.891,\"# ##0,00\")", "1,2 34,568")]
    [TestCase("en-US", "TEXT(-1234.5,\"$#,##0.00\")", "-$1,234.50")]
    [TestCase("en-US", "TEXT(46000.75,\"dd/mm/yyyy hh:mm\")", "09/12/2025 18:00")]
    [TestCase("en-US", "TEXT(46000.75,\"d mmmm yyyy\")", "9 December 2025")]
    [TestCase("en-US", "TEXT(46000.75,\"dddd ddd mmm\")", "Tuesday Tue Dec")]
    [TestCase("en-US", "TEXT(46000.75,\"yyyy/mm/dd\")", "2025/12/09")]
    [TestCase("en-US", "TEXT(46000.75,\"h:mm AM/PM\")", "6:00 PM")]
    [TestCase("en-US", "TEXT(46000.75,\"[$-409]dddd d mmmm yyyy\")", "Tuesday 9 December 2025")]
    [TestCase("en-US", "TEXT(46000.75,\"[$-407]dddd d mmmm yyyy\")", "Dienstag 9 Dezember 2025")]
    [TestCase("en-US", "TEXT(46000.75,\"[$-40C]dddd d mmmm yyyy\")", "mardi 9 d\u00E9cembre 2025")]
    [TestCase("en-US", "TEXT(46000.75,\"[$-F800]dddd, mmmm dd, yyyy\")", "Tuesday, December 9, 2025")]
    [TestCase("en-US", "TEXT(46000.75,\"[$-F400]h:mm:ss AM/PM\")", "6:00:00 PM")]
    [TestCase("en-US", "TEXT(46000.75,\"m/d/yyyy\")", "12/9/2025")]
    [TestCase("en-US", "TEXT(1234.5,\"General\")", "1234.5")]
    [TestCase("en-US", "TEXT(0.00001234,\"General\")", "0.00001234")]
    [TestCase("en-US", "TEXT(1234567.891,\"#.##0,00\")", "1234567.89100")]
    [TestCase("en-US", "TEXT(1234567.891,\"#,##0.00\")", "1,234,567.89")]
    [TestCase("en-US", "TEXT(46000,\"mmm\")", "Dec")]
    [TestCase("en-US", "TEXT(46000,\"mmmm\")", "December")]
    [TestCase("en-US", "TEXT(46000,\"mmmmm\")", "D")]
    [TestCase("en-US", "TEXT(46000,\"ddd\")", "Tue")]
    [TestCase("en-US", "TEXT(46000,\"dddd\")", "Tuesday")]
    [TestCase("en-US", "TEXT(46000,\"dd/mmm/yy\")", "09/Dec/25")]
    [TestCase("en-US", "TEXT(1234.5,\"$#,##0.00;($#,##0.00)\")", "$1,234.50")]
    [TestCase("en-US", "TEXT(12345678.9,\"#,##0\")", "12,345,679")]
    [TestCase("en-US", "TEXT(\"1,5\",\"0.00\")", "1,5")]
    [TestCase("en-US", "TEXT(\"3/4/2026\",\"yyyy-mm-dd\")", "2026-03-04")]
    [TestCase("ja-JP", "TEXT(1234.5,\"#,##0.00\")", "1,234.50")]
    [TestCase("ja-JP", "TEXT(1234.5,\"0,00\")", "1,235")]
    [TestCase("ja-JP", "TEXT(1234567.891,\"# ##0,00\")", "1,2 34,568")]
    [TestCase("ja-JP", "TEXT(-1234.5,\"$#,##0.00\")", "-$1,234.50")]
    [TestCase("ja-JP", "TEXT(46000.75,\"dd/mm/yyyy hh:mm\")", "09/12/2025 18:00")]
    [TestCase("ja-JP", "TEXT(46000.75,\"d mmmm yyyy\")", "9 12\u6708 2025")]
    [TestCase("ja-JP", "TEXT(46000.75,\"yyyy/mm/dd\")", "2025/12/09")]
    [TestCase("ja-JP", "TEXT(46000.75,\"h:mm AM/PM\")", "6:00 \u5348\u5F8C")]
    [TestCase("ja-JP", "TEXT(46000.75,\"[$-409]dddd d mmmm yyyy\")", "Tuesday 9 December 2025")]
    [TestCase("ja-JP", "TEXT(46000.75,\"[$-407]dddd d mmmm yyyy\")", "Dienstag 9 Dezember 2025")]
    [TestCase("ja-JP", "TEXT(46000.75,\"[$-40C]dddd d mmmm yyyy\")", "mardi 9 d\u00E9cembre 2025")]
    [TestCase("ja-JP", "TEXT(46000.75,\"[$-F400]h:mm:ss AM/PM\")", "18:00:00")]
    [TestCase("ja-JP", "TEXT(46000.75,\"m/d/yyyy\")", "12/9/2025")]
    [TestCase("ja-JP", "TEXT(1234567.891,\"#.##0,00\")", "1234567.89100")]
    [TestCase("ja-JP", "TEXT(1234567.891,\"#,##0.00\")", "1,234,567.89")]
    [TestCase("ja-JP", "TEXT(46000,\"mmmm\")", "12\u6708")]
    [TestCase("ja-JP", "TEXT(46000,\"mmmmm\")", "1")]
    [TestCase("ja-JP", "TEXT(46000,\"ddd\")", "\u706B")]
    [TestCase("ja-JP", "TEXT(46000,\"dddd\")", "\u706B\u66DC\u65E5")]
    [TestCase("ja-JP", "TEXT(1234.5,\"$#,##0.00;($#,##0.00)\")", "$1,234.50")]
    [TestCase("ja-JP", "TEXT(12345678.9,\"#,##0\")", "12,345,679")]
    [TestCase("ja-JP", "TEXT(\"1,5\",\"0.00\")", "1,5")]
    [TestCase("ja-JP", "TEXT(\"3/4/2026\",\"yyyy-mm-dd\")", "3/4/2026")]
    [TestCase("fr-FR", "TEXT(46000.75,\"d mmmm yyyy\")", "d d\u00E9cembre yyyy")]
    [TestCase("fr-FR", "TEXT(46000.75,\"[$-40C]dddd d mmmm yyyy\")", "dddd d d\u00E9cembre yyyy")]
    [TestCase("fr-FR", "TEXT(46000,\"mmmm\")", "d\u00E9cembre")]
    [TestCase("tr-TR", "TEXT(46000.75,\"h:mm AM/PM\")", "h:mm \u00D6S")]
    [TestCase("tr-TR", "TEXT(46000.75,\"[$-F800]dddd, mmmm dd, yyyy\")", "9 Aral\u0131k 2025 Sal\u0131")]
    [TestCase("en-US", "TEXT(46000.75,\"T.M.JJJJ\")", "#VALUE!")]
    [TestCase("en-US", "TEXT(46000,\"TT.MM.JJJJ\")", "#VALUE!")]
    [TestCase("en-US", "TEXT(46000,\"jj/mm/aaaa\")", "#VALUE!")]
    [TestCase("en-US", "TEXT(1234.5,\"Standard\")", "#VALUE!")]
    [TestCase("ja-JP", "TEXT(46000.75,\"T.M.JJJJ\")", "#VALUE!")]
    [TestCase("ja-JP", "TEXT(1234.5,\"General\")", "#VALUE!")]
    [TestCase("ja-JP", "TEXT(0.00001234,\"General\")", "#VALUE!")]
    [TestCase("ja-JP", "TEXT(46000,\"TT.MM.JJJJ\")", "#VALUE!")]
    [TestCase("ja-JP", "TEXT(46000,\"jj/mm/aaaa\")", "#VALUE!")]
    [TestCase("ja-JP", "TEXT(1234.5,\"Standard\")", "#VALUE!")]
    [TestCase("de-CH", "TEXT(1234.5,\"#,##0.00\")", "1,234.50")]
    [TestCase("de-CH", "TEXT(1234.5,\"0,00\")", "12,35")]
    [TestCase("de-CH", "TEXT(1234567.891,\"# ##0,00\")", "12 345,68")]
    [TestCase("de-CH", "TEXT(-1234.5,\"$#,##0.00\")", "-$1,234.50")]
    [TestCase("de-CH", "TEXT(46000.75,\"dd/mm/yyyy hh:mm\")", "#VALUE!")]
    [TestCase("de-CH", "TEXT(46000.75,\"d mmmm yyyy\")", "d 00 yyyy")]
    [TestCase("de-CH", "TEXT(46000.75,\"dddd ddd mmm\")", "dddd ddd 00")]
    [TestCase("de-CH", "TEXT(46000.75,\"T.M.JJJJ\")", "9.12.2025")]
    [TestCase("de-CH", "TEXT(46000.75,\"yyyy/mm/dd\")", "#VALUE!")]
    [TestCase("de-CH", "TEXT(46000.75,\"h:mm AM/PM\")", "6:00 PM")]
    [TestCase("de-CH", "TEXT(46000.75,\"[$-409]dddd d mmmm yyyy\")", "dddd d 00 yyyy")]
    [TestCase("de-CH", "TEXT(46000.75,\"[$-407]dddd d mmmm yyyy\")", "dddd d 00 yyyy")]
    [TestCase("de-CH", "TEXT(46000.75,\"[$-40C]dddd d mmmm yyyy\")", "dddd d 00 yyyy")]
    [TestCase("de-CH", "TEXT(46000.75,\"[$-F800]dddd, mmmm dd, yyyy\")", "Dienstag, 9. Dezember 2025")]
    [TestCase("de-CH", "TEXT(46000.75,\"[$-F400]h:mm:ss AM/PM\")", "18:00:00")]
    [TestCase("de-CH", "TEXT(46000.75,\"m/d/yyyy\")", "0/d/yyyy")]
    [TestCase("de-CH", "TEXT(1234.5,\"General\")", "#VALUE!")]
    [TestCase("de-CH", "TEXT(0.00001234,\"General\")", "#VALUE!")]
    [TestCase("de-CH", "TEXT(1234567.891,\"#.##0,00\")", "1234567.891,00")]
    [TestCase("de-CH", "TEXT(1234567.891,\"#,##0.00\")", "1234,567.89")]
    [TestCase("de-CH", "TEXT(46000,\"TT.MM.JJJJ\")", "09.12.2025")]
    [TestCase("de-CH", "TEXT(46000,\"jj/mm/aaaa\")", "25/00/Dienstag")]
    [TestCase("de-CH", "TEXT(1234.5,\"Standard\")", "1234.5")]
    [TestCase("de-CH", "TEXT(46000,\"mmm\")", "00")]
    [TestCase("de-CH", "TEXT(46000,\"mmmm\")", "00")]
    [TestCase("de-CH", "TEXT(46000,\"mmmmm\")", "00")]
    [TestCase("de-CH", "TEXT(46000,\"ddd\")", "ddd")]
    [TestCase("de-CH", "TEXT(46000,\"dddd\")", "dddd")]
    [TestCase("de-CH", "TEXT(46000,\"dd/mmm/yy\")", "#VALUE!")]
    [TestCase("de-CH", "TEXT(1234.5,\"$#,##0.00;($#,##0.00)\")", "$1,234.50")]
    [TestCase("de-CH", "TEXT(12345678.9,\"#,##0\")", "12345,679")]
    [TestCase("de-CH", "TEXT(\"1,5\",\"0.00\")", "1,5")]
    [TestCase("de-CH", "TEXT(\"3/4/2026\",\"yyyy-mm-dd\")", "yyyy-00-dd")]
    [TestCase("de-DE", "TEXT(1234.5,\"#,##0.00\")", "1234,5000")]
    [TestCase("de-DE", "TEXT(1234.5,\"0,00\")", "1234,50")]
    [TestCase("de-DE", "TEXT(1234567.891,\"# ##0,00\")", "1234 567,89")]
    [TestCase("de-DE", "TEXT(-1234.5,\"$#,##0.00\")", "-$1234,5000")]
    [TestCase("de-DE", "TEXT(46000.75,\"dd/mm/yyyy hh:mm\")", "#VALUE!")]
    [TestCase("de-DE", "TEXT(46000.75,\"d mmmm yyyy\")", "d 00 yyyy")]
    [TestCase("de-DE", "TEXT(46000.75,\"dddd ddd mmm\")", "dddd ddd 00")]
    [TestCase("de-DE", "TEXT(46000.75,\"T.M.JJJJ\")", "9.12.2025")]
    [TestCase("de-DE", "TEXT(46000.75,\"yyyy/mm/dd\")", "#VALUE!")]
    [TestCase("de-DE", "TEXT(46000.75,\"h:mm AM/PM\")", "6:00 PM")]
    [TestCase("de-DE", "TEXT(46000.75,\"[$-409]dddd d mmmm yyyy\")", "dddd d 00 yyyy")]
    [TestCase("de-DE", "TEXT(46000.75,\"[$-407]dddd d mmmm yyyy\")", "dddd d 00 yyyy")]
    [TestCase("de-DE", "TEXT(46000.75,\"[$-40C]dddd d mmmm yyyy\")", "dddd d 00 yyyy")]
    [TestCase("de-DE", "TEXT(46000.75,\"[$-F800]dddd, mmmm dd, yyyy\")", "#VALUE!")]
    [TestCase("de-DE", "TEXT(46000.75,\"[$-F400]h:mm:ss AM/PM\")", "18:00:00")]
    [TestCase("de-DE", "TEXT(46000.75,\"m/d/yyyy\")", "0/d/yyyy")]
    [TestCase("de-DE", "TEXT(1234.5,\"General\")", "#VALUE!")]
    [TestCase("de-DE", "TEXT(0.00001234,\"General\")", "#VALUE!")]
    [TestCase("de-DE", "TEXT(1234567.891,\"#.##0,00\")", "1.234.567,89")]
    [TestCase("de-DE", "TEXT(1234567.891,\"#,##0.00\")", "1234567,89100")]
    [TestCase("de-DE", "TEXT(46000,\"TT.MM.JJJJ\")", "09.12.2025")]
    [TestCase("de-DE", "TEXT(46000,\"jj/mm/aaaa\")", "25/00/Dienstag")]
    [TestCase("de-DE", "TEXT(1234.5,\"Standard\")", "1234,5")]
    [TestCase("de-DE", "TEXT(46000,\"mmm\")", "00")]
    [TestCase("de-DE", "TEXT(46000,\"mmmm\")", "00")]
    [TestCase("de-DE", "TEXT(46000,\"mmmmm\")", "00")]
    [TestCase("de-DE", "TEXT(46000,\"ddd\")", "ddd")]
    [TestCase("de-DE", "TEXT(46000,\"dddd\")", "dddd")]
    [TestCase("de-DE", "TEXT(46000,\"dd/mmm/yy\")", "#VALUE!")]
    [TestCase("de-DE", "TEXT(1234.5,\"$#,##0.00;($#,##0.00)\")", "$1234,5000")]
    [TestCase("de-DE", "TEXT(12345678.9,\"#,##0\")", "12345678,90")]
    [TestCase("de-DE", "TEXT(\"1,5\",\"0.00\")", "002")]
    [TestCase("de-DE", "TEXT(\"3/4/2026\",\"yyyy-mm-dd\")", "yyyy-00-dd")]
    [TestCase("fr-FR", "TEXT(1234.5,\"#,##0.00\")", "1234,50.00")]
    [TestCase("fr-FR", "TEXT(1234.5,\"0,00\")", "1234,50")]
    [TestCase("fr-FR", "TEXT(-1234.5,\"$#,##0.00\")", "-$1234,50.00")]
    [TestCase("fr-FR", "TEXT(46000.75,\"dd/mm/yyyy hh:mm\")", "#VALUE!")]
    [TestCase("fr-FR", "TEXT(46000.75,\"T.M.JJJJ\")", "T.12.mardi")]
    [TestCase("fr-FR", "TEXT(46000.75,\"yyyy/mm/dd\")", "#VALUE!")]
    [TestCase("fr-FR", "TEXT(46000.75,\"h:mm AM/PM\")", "6:00 PM")]
    [TestCase("fr-FR", "TEXT(46000.75,\"[$-409]dddd d mmmm yyyy\")", "dddd d December yyyy")]
    [TestCase("fr-FR", "TEXT(46000.75,\"[$-407]dddd d mmmm yyyy\")", "dddd d Dezember yyyy")]
    [TestCase("fr-FR", "TEXT(46000.75,\"[$-F800]dddd, mmmm dd, yyyy\")", "#VALUE!")]
    [TestCase("fr-FR", "TEXT(46000.75,\"[$-F400]h:mm:ss AM/PM\")", "18:00:00")]
    [TestCase("fr-FR", "TEXT(46000.75,\"m/d/yyyy\")", "12/d/yyyy")]
    [TestCase("fr-FR", "TEXT(1234.5,\"General\")", "#VALUE!")]
    [TestCase("fr-FR", "TEXT(0.00001234,\"General\")", "#VALUE!")]
    [TestCase("fr-FR", "TEXT(1234567.891,\"#.##0,00\")", "1234.567,89")]
    [TestCase("fr-FR", "TEXT(1234567.891,\"#,##0.00\")", "1234567,891.00")]
    [TestCase("fr-FR", "TEXT(46000,\"TT.MM.JJJJ\")", "TT.12.mardi")]
    [TestCase("fr-FR", "TEXT(46000,\"jj/mm/aaaa\")", "09/12/2025")]
    [TestCase("fr-FR", "TEXT(1234.5,\"Standard\")", "1234,5")]
    [TestCase("fr-FR", "TEXT(46000,\"mmmmm\")", "d")]
    [TestCase("fr-FR", "TEXT(46000,\"ddd\")", "ddd")]
    [TestCase("fr-FR", "TEXT(46000,\"dddd\")", "dddd")]
    [TestCase("fr-FR", "TEXT(46000,\"dd/mmm/yy\")", "#VALUE!")]
    [TestCase("fr-FR", "TEXT(1234.5,\"$#,##0.00;($#,##0.00)\")", "$1234,50.00")]
    [TestCase("fr-FR", "TEXT(12345678.9,\"#,##0\")", "12345678,90")]
    [TestCase("fr-FR", "TEXT(\"1,5\",\"0.00\")", "0.02")]
    [TestCase("fr-FR", "TEXT(\"3/4/2026\",\"yyyy-mm-dd\")", "yyyy-04-dd")]
    [TestCase("tr-TR", "TEXT(1234.5,\"#,##0.00\")", "1234,5000")]
    [TestCase("tr-TR", "TEXT(1234.5,\"0,00\")", "1234,50")]
    [TestCase("tr-TR", "TEXT(1234567.891,\"# ##0,00\")", "1234 567,89")]
    [TestCase("tr-TR", "TEXT(-1234.5,\"$#,##0.00\")", "-$1234,5000")]
    [TestCase("tr-TR", "TEXT(46000.75,\"dd/mm/yyyy hh:mm\")", "00/mm/2025 hh:mm")]
    [TestCase("tr-TR", "TEXT(46000.75,\"d mmmm yyyy\")", "0 mmmm 2025")]
    [TestCase("tr-TR", "TEXT(46000.75,\"dddd ddd mmm\")", "00 00 mmm")]
    [TestCase("tr-TR", "TEXT(46000.75,\"T.M.JJJJ\")", "T.M.JJJJ")]
    [TestCase("tr-TR", "TEXT(46000.75,\"yyyy/mm/dd\")", "2025/mm/00")]
    [TestCase("tr-TR", "TEXT(46000.75,\"[$-409]dddd d mmmm yyyy\")", "00 0 mmmm 2025")]
    [TestCase("tr-TR", "TEXT(46000.75,\"[$-407]dddd d mmmm yyyy\")", "00 0 mmmm 2025")]
    [TestCase("tr-TR", "TEXT(46000.75,\"[$-40C]dddd d mmmm yyyy\")", "00 0 mmmm 2025")]
    [TestCase("tr-TR", "TEXT(46000.75,\"[$-F400]h:mm:ss AM/PM\")", "18:00:00")]
    [TestCase("tr-TR", "TEXT(46000.75,\"m/d/yyyy\")", "#VALUE!")]
    [TestCase("tr-TR", "TEXT(1234.5,\"General\")", "18190301903r5l")]
    [TestCase("tr-TR", "TEXT(0.00001234,\"General\")", "0190011900r1l")]
    [TestCase("tr-TR", "TEXT(1234567.891,\"#.##0,00\")", "1.234.567,89")]
    [TestCase("tr-TR", "TEXT(1234567.891,\"#,##0.00\")", "1234567,89100")]
    [TestCase("tr-TR", "TEXT(46000,\"TT.MM.JJJJ\")", "TT.MM.JJJJ")]
    [TestCase("tr-TR", "TEXT(46000,\"jj/mm/aaaa\")", "#VALUE!")]
    [TestCase("tr-TR", "TEXT(1234.5,\"Standard\")", "12t5005r0")]
    [TestCase("tr-TR", "TEXT(46000,\"mmm\")", "mmm")]
    [TestCase("tr-TR", "TEXT(46000,\"mmmm\")", "mmmm")]
    [TestCase("tr-TR", "TEXT(46000,\"mmmmm\")", "mmmmm")]
    [TestCase("tr-TR", "TEXT(46000,\"ddd\")", "00")]
    [TestCase("tr-TR", "TEXT(46000,\"dddd\")", "00")]
    [TestCase("tr-TR", "TEXT(46000,\"dd/mmm/yy\")", "00/mmm/25")]
    [TestCase("tr-TR", "TEXT(1234.5,\"$#,##0.00;($#,##0.00)\")", "$1234,5000")]
    [TestCase("tr-TR", "TEXT(12345678.9,\"#,##0\")", "12345678,90")]
    [TestCase("tr-TR", "TEXT(\"1,5\",\"0.00\")", "002")]
    [TestCase("tr-TR", "TEXT(\"3/4/2026\",\"yyyy-mm-dd\")", "2026-mm-00")]
    [Issue("359")]
    public void Format_has_the_letters_and_the_separators_of_the_language(string culture, string formula, string expected)
    {
        Assert.AreEqual(expected, Evaluate(culture, formula));
    }

    // The recorded result has a different space than .NET, and the other results are not recorded. The rules for the space are
    // those of the recorded formats for the settings of South Africa.
    [TestCase("fr-FR", "TEXT(1234567.891,\"# ##0,00\")", "1\u202F234\u202F567,89")]
    [TestCase("fr-FR", "TEXT(1234567.891,\"# ##0 k\")", "1\u202F235k")]
    // Excel gives the format "# ##0 €" to a cell with the text "5 €", and the documentation has "0,00 €".
    [TestCase("fr-FR", "TEXT(5,\"# ##0 \u20AC;[Red]-# ##0 \u20AC\")", "5 \u20AC")]
    [TestCase("fr-FR", "TEXT(23.5,\"0,00 \u20AC\")", "23,50 \u20AC")]
    [TestCase("sv-SE", "TEXT(1234567,\"# ##0 kr\")", "1\u00A0234\u00A0567 kr")]
    // A group separator that is not after a digit is a text. Several separators are one text.
    [TestCase("de-DE", "TEXT(5,\"Vol. 0\")", "Vol. 5")]
    [TestCase("de-DE", "TEXT(5000,\"0x.0\")", "500x.0")]
    [TestCase("de-DE", "TEXT(5,\"x..0\")", "x.5")]
    [TestCase("de-DE", "TEXT(1234567,\"0.\")", "1235")]
    [TestCase("de-DE", "TEXT(1234567,\"0.a0\")", "123456a7")]
    [TestCase("de-DE", "TEXT(1234.5,\"#.##0 ?/?\")", "1.234 1/2")]
    [TestCase("de-DE", "TEXT(\"a\",\"x..@\")", "x.a")]
    [TestCase("de-CH", "TEXT(5,\"x\u2019 0\")", "x\u2019 5")]
    [TestCase("fr-FR", "TEXT(\"a\",\"  @\")", "\u202Fa")]
    [TestCase("fr-FR", "TEXT(0,\"  m\")", " 1")]
    // A bracket needs an end.
    [TestCase("de-DE", "TEXT(9,\"0[>5\")", "#VALUE!")]
    [TestCase("ja-JP", "TEXT(9,\"[>5\")", "#VALUE!")]
    // The calendar is also for the month.
    [TestCase("tr-TR", "TEXT(45000.5,\"B2gg.aa.yyyy\")", "23.08.1444")]
    [TestCase("tr-TR", "TEXT(45000.5,\"B2yyyy.aa ss:dd\")", "1444.08 12:00")]
    // A language before the calendar has priority, as in the recorded result for [$-411]B2.
    [TestCase("tr-TR", "TEXT(45000.5,\"[$-41F]B2yyyy.aa\")", "2023.03")]
    [TestCase("tr-TR", "TEXT(45000.5,\"B2aa\")", "08")]
    [TestCase("tr-TR", "TEXT(45000.5,\"B2aa/dd\")", "08/00")]
    [TestCase("tr-TR", "TEXT(45000.5,\"B1gg.aa.yyyy\")", "15.03.2023")]
    // The character U+F8FF is a usual text.
    [TestCase("tr-TR", "TEXT(45000.5,\"\uF8FFaa\uF8FFa\")", "\uF8FF03\uF8FF3")]
    [TestCase("tr-TR", "TEXT(45000.5,\"[>50000]aa;yy\uF8FFaa\")", "23\uF8FF03")]
    [TestCase("de-DE", "TEXT(45000.5,\"0;0;0\"\"MM\"\"\")&TEXT(45000.5,\"MM;0\")", "4500103")]
    [TestCase("tr-TR", "TEXT(45000.5,\"B1[Red]B2aa\")&TEXT(45000.5,\"B1B2aa.gg\")", "0808.23")]
    // The time rounds to a day that Excel does not have.
    [TestCase("de-DE", "TEXT(2958465.99999999,\"mm\")", "#VALUE!")]
    [TestCase("en-US", "TEXT(2958465.99999999,\"h:mm\")", "#VALUE!")]
    [TestCase("en-US", "TEXT(2958465+0.999999994,\"h:mm\")", "#VALUE!")]
    [TestCase("en-US", "TEXT(2958465.99999999,\"[<5]h:mm;General\")", "2958466")]
    [TestCase("en-US", "TEXT(2958465.99999999,\"[<5]h:mm;0.00000000\")", "2958465.99999999")]
    [TestCase("en-US", "TEXT(1.99995,\"[>=40000]yyyy-mm-dd;General\")", "1.99995")]
    [TestCase("en-US", "TEXT(0.99995,\"[<1]0.00000;yyyy\")", "0.99995")]
    [TestCase("en-US", "TEXT(2958465.99999999,\"[h]:mm\")", "#VALUE!")] // Not recorded
    [TestCase("en-US", "TEXT(2958465.99999999,\"yyyy\")", "#VALUE!")]
    [TestCase("tr-TR", "TEXT(46022.999999,\"gg.aa.yyyy\")", "01.01.2026")]
    // These results for negative numbers, fractions and the Chinese form of AM/PM in other cultures are not recorded.
    [TestCase("en-US", "TEXT(-5,\"[>100]h:mm;0\")", "-5")]
    [TestCase("en-US", "TEXT(-5,\"yyyy;0\")", "5")]
    [TestCase("en-US", "TEXT(-5,\"0;yyyy\")", "#VALUE!")]
    [TestCase("en-US", "TEXT(-5,\"[>=1]yyyy-mm-dd;General\")", "-5")]
    [TestCase("en-US", "TEXT(-5.25,\"[>100]h:mm;0.##\")", "-5.25")]
    [TestCase("de-DE", "TEXT(-1.75,\"[h]:mm\")", "#VALUE!")]
    [TestCase("de-DE", "TEXT(-1.75,\"[h] MM\")", "#VALUE!")]
    [TestCase("de-DE", "TEXT(-1.75,\"[h]\")", "-42")]
    [TestCase("tr-TR", "TEXT(-1.75,\"[s]:dd\")", "#VALUE!")]
    [TestCase("tr-TR", "TEXT(-1.75,\"[s] aa\")", "#VALUE!")]
    [TestCase("de-DE", "TEXT(60,\"[ss]:mm\")", "00:720")]
    [TestCase("de-DE", "TEXT(1,\"mm:[ss]\")", "#VALUE!")]
    [TestCase("de-DE", "TEXT(1,\"mm:[m]\")", "#VALUE!")]
    [TestCase("de-DE", "TEXT(46000.75,\"mm [h]\")", "00 12")]
    [TestCase("de-DE", "TEXT(46000.75,\"[m]:ss m [$-407]\")", "66241080:00 720 ")]
    [TestCase("de-DE", "TEXT(60,\"[ss]:mm mm[Rot]\")", "00:720 720")]
    [TestCase("tr-TR", "TEXT(46022.999995,\"aa.yyyy,0\")", "12.2025,6")]
    [TestCase("tr-TR", "TEXT(46022.9999999,\"aa.yyyy,0\")", "01.2026,0")]
    [TestCase("de-DE", "TEXT(46000.75,\"[m]:ss m\")", "66241080:00 720")]
    [TestCase("de-DE", "TEXT(46000.75,\"[h]:mmm\")", "1104018:00")]
    [TestCase("de-DE", "TEXT(60,\"[ss]:mm MM\")", "00:720 02")]
    [TestCase("de-DE", "TEXT(1.123456,\"[hh] mm ss mm\")", "26 57 47 57")]
    // These formulas are not recorded. The number meets no condition, or the format also has a section for text. Or a section with a
    // condition has only a text or no text. The repository DnaCalc/DnaCalc has the recorded rule for [>5]0;@.
    [TestCase("en-US", "TEXT(45000,\"[>50000]yyyy-mm-dd\")", "45000")]
    [TestCase("en-US", "TEXT(-5,\"[<0]yyyy-mm-dd\")", "#VALUE!")]
    [TestCase("en-US", "TEXT(1,\"[>5]0\")", "1")]
    [TestCase("en-US", "TEXT(1/3,\"[>5]0\")", "0.333333333")]
    [TestCase("en-US", "TEXT(-5,\"[>0]0\")", "5")]
    [TestCase("en-US", "TEXT(-10,\"[>5]\"\"big\"\"\")", "-10")]
    [TestCase("en-US", "TEXT(-1/3,\"[>5]\"\"big\"\"\")", "-0.333333333")]
    [TestCase("en-US", "TEXT(-5,\"[<0]\"\"neg\"\"\")", "neg")]
    [TestCase("en-US", "TEXT(-5,\"[<5]\"\"[<5]\"\"%\")", "-[<5]%")]
    [TestCase("en-US", "TEXT(5,\"[<0]\"\"neg\"\"\")", "5")]
    [TestCase("en-US", "TEXT(1234567890123445,\"[<5]0\")", "1.23457E+15")]
    [TestCase("en-US", "TEXT(1234567890123445,\"?/?\")", "#VALUE!")]
    [TestCase("en-US", "TEXT(5,\"[=0];General\")", "5")]
    [TestCase("en-US", "TEXT(0,\"[=0];General\")", "0")]
    [TestCase("en-US", "TEXT(1,\"[>5]0;[<3]\")", "1")]
    [TestCase("en-US", "TEXT(-5,\"[<0]\")", "-5")]
    [TestCase("en-US", "TEXT(-5,\"[<5]\")", "-5")]
    [TestCase("en-US", "TEXT(5,\"[Red][=0];General\")", "5")]
    [TestCase("en-US", "TEXT(-5,\"[=0][Red];General\")", "-5")]
    [TestCase("en-US", "TEXT(-5,\"[$-409][=0];General\")", "-5")]
    [TestCase("en-US", "TEXT(1,\"[>5]0;[Red][<3]\")", "1")]
    [TestCase("en-US", "TEXT(-5,\"[Red][<0]\")", "-5")]
    [TestCase("en-US", "TEXT(1,\"[>5]0;@\")", "#VALUE!")]
    [TestCase("en-US", "TEXT(-5,\"[=0]\"\"-\"\";0;@\")", "-5")]
    [TestCase("en-US", "TEXT(-1.25,\"[>=100]0;0.00;@\")", "-1.25")]
    [TestCase("en-US", "TEXT(123456789.12,\"[=0]\"\"-\"\";0.00;@\")", "123456789.12")]
    [TestCase("en-US", "TEXT(123456789012,\"[<5]0;0;@\")", "123456789012")]
    [TestCase("en-US", "TEXT(5,\"b1%;yyyy\")", "%")]
    [TestCase("en-US", "TEXT(-5,\"[<0]yyyy;@\")", "#VALUE!")]
    [TestCase("en-US", "TEXT(5,\"[=0]\"\"\"\";@\")", "#VALUE!")]
    [TestCase("en-US", "TEXT(5,\"[=1]\"\"Yes\"\";[=0]\"\"No\"\";@\")", "#VALUE!")]
    [TestCase("en-US", "TEXT(1,\"[>5]0;[>3]0\")", "#VALUE!")]
    [TestCase("en-US", "TEXT(1,\"[>5]yyyy;[>3]0\")", "#VALUE!")]
    [TestCase("en-US", "TEXT(5,\"b1%;0\")", "%")]
    [TestCase("tr-TR", "TEXT(1.75,\"[s]:dd:nn\")", "42:00:00")]
    // A condition does not change how the section shows a number. The results are not recorded.
    [TestCase("en-US", "TEXT(1234567,\"[Red][>5]0,\")", "1235")]
    [TestCase("en-US", "TEXT(7.5,\"[>5]General\")", "7.5")]
    [TestCase("en-US", "TEXT(7.5,\"[>5]# ?/?\")", "7 1/2")]
    [TestCase("en-US", "TEXT(7.5,\"[>5]h:mm\")", "12:00")]
    [TestCase("en-US", "TEXT(7.5,\"[>5]0.0E+0\")", "7.5E+0")]
    // These characters show as text. The results are not recorded.
    [TestCase("en-US", "TEXT(46000,\"ddd\"&CHAR(10)&\"d\")", "Tue\n9")]
    [TestCase("en-US", "TEXT(5,\"0`\")", "5`")]
    [TestCase("en-US", "TEXT(5,\"0]\")", "5]")]
    [TestCase("en-US", "TEXT(5,\"0\"&CHAR(127))", "5\u007F")]
    // A whole number has no fraction. It can have the same text as the number. The results are not recorded.
    [TestCase("en-US", "TEXT(5,\"# #/#\")", "5")]
    [TestCase("en-US", "TEXT(0,\"# #/#\")", "0")]
    [TestCase("en-US", "TEXT(5,\"# #/8\")", "5")]
    [TestCase("en-US", "TEXT(5,\"0 1/8\")", "5")]
    [TestCase("en-US", "TEXT(3,\"# 1/2\")", "3")]
    [TestCase("en-US", "TEXT(1E+23,\"0 #/#\")", "100000000000000000000000")]
    [TestCase("en-US", "TEXT(4096,\"?/8;0\")", "#VALUE!")]
    [TestCase("en-US", "TEXT(4096,\"General;?/8\")", "4096")]
    [TestCase("en-US", "TEXT(-1.75,\"[h]\"\"x\"\"\")", "-42x")]
    [TestCase("en-US", "TEXT(0.75,\"上午/下午h:mm\")", "下午6:00")]
    [TestCase("de-DE", "TEXT(0.25,\"上午/下午h:mm\")", "上午6:00")]
    [TestCase("de-DE", "TEXT(\"a\",\"上午/下午\")", "a")]
    // The narrow space of the group separator stays beside a section with the time of the operating system.
    [TestCase("fr-FR", "TEXT(1234567,\"[<1][$-F400];# ##0\")", "1\u202F234\u202F567")]
    [TestCase("fr-FR", "TEXT(1234.5,\"# ##0,00\u00A0\u20AC\")", "1\u202F234,50\u00A0\u20AC")]
    [TestCase("fr-FR", "TEXT(1234.5,\"# ##0,00\"\" \u20AC\"\"\")", "1\u202F234,50 \u20AC")]
    [TestCase("fr-FR", "TEXT(1.5,\"# ?/?\")", "#VALUE!")]
    // A no-break space is not a separator, also if .NET has it in the culture.
    [TestCase("cs-CZ", "TEXT(1234.5,\"0,00\u00A0K\u010D\")", "1234,50\u00A0K\u010D")]
    [TestCase("sv-SE", "TEXT(0.25,\"0\u00A0%\")", "25\u00A0%")]
    [TestCase("pl-PL", "TEXT(1234567,\"# ##0\")", "1\u00A0234\u00A0567")]
    [TestCase("pl-PL", "TEXT(1234567,\"# ##0 \")", "1\u00A0235")]
    // The minute and the month have the same rounding as the other parts.
    [TestCase("de-DE", "TEXT(59.96/86400,\"mm:ss,0\")", "01:00,0")]
    [TestCase("de-DE", "TEXT(59.94/86400,\"mm:ss,0\")", "00:59,9")]
    [TestCase("de-DE", "TEXT(59.996/86400,\"mm:ss,00\")", "01:00,00")]
    [TestCase("tr-TR", "TEXT(59.96/86400,\"dd:nn,0\")", "01:00,0")]
    [TestCase("tr-TR", "TEXT(46022.999999,\"gg.aa.yyyy ss:dd\")", "01.01.2026 00:00")]
    [TestCase("tr-TR", "TEXT(46022.75,\"gg aaaa yyyy ss:dd\")", "31 Aral\u0131k 2025 18:00")]
    [TestCase("fi-FI", "TEXT(46000,\"[$\u20AC-40B]p.k.vvvv\")", "\u20AC9.12.2025")]
    // In .NET, these cultures have separators that Windows does not have.
    [TestCase("ar-EG", "TEXT(1234.5,\"0.00\")", "1234\u066B50")]
    [TestCase("fa-IR", "TEXT(1234.5,\"0.00\")", "1234\u066B50")]
    // The recorded format "@." is not valid in English.
    [TestCase("de-DE", "TEXT(\"abc\",\"@,\")", "#VALUE!")]
    [TestCase("de-DE", "TEXT(\"abc\",\"x,@\")", "#VALUE!")]
    [TestCase("de-DE", "TEXT(\"abc\",\"@.\")", "abc.")]
    // Only the minute directly before the second is a minute.
    [TestCase("de-DE", "TEXT(46000.75,\"TT.MM mm:ss\")", "09.12 00:00")]
    [TestCase("de-DE", "TEXT(46000.75,\"JJJJ-MMM mm:ss,0\")", "2025-Dez 00:00,0")]
    [TestCase("de-DE", "TEXT(46000.75,\"MM TT mm:ss\")", "12 09 00:00")]
    [TestCase("de-DE", "TEXT(0.51,\"hh:MM:ss\")", "12:14:24")]
    [TestCase("de-DE", "TEXT(46000.75,\"hh:mm MM/JJJJ\")", "18:00 12/2025")]
    [TestCase("de-DE", "TEXT(46000.75,\"hh:mm M/MM\")", "18:00 12/12")]
    [TestCase("de-DE", "TEXT(46000.75,\"M MM mm:ss\")", "12 12 00:00")]
    [TestCase("de-DE", "TEXT(46000.7604,\"hh:MM mm M\")", "18:14 14 12")]
    [TestCase("de-DE", "TEXT(46000.7604,\"MM:ss mm MMM\")", "14:59 14 Dez")]
    // The minute has the digits of the language. The same formats have these results in English.
    [TestCase("de-DE", "TEXT(0.75,\"[$-2000401]hh:mm\")", "\u0661\u0668:\u0660\u0660")]
    [TestCase("en-US", "TEXT(0.75,\"[$-2000401]hh:mm\")", "\u0661\u0668:\u0660\u0660")]
    [TestCase("de-DE", "TEXT(0.548675925925926,\"[$-1B000409]hh:mm:ss,000\")", "\u5341\u4E09:\u5341:\u3007\u4E94,\u516D\u3007\u3007")]
    [TestCase("tr-TR", "TEXT(0.5034722222,\"[$-2000401]s:d:dd:ddd\")", "\u0661\u0662:\u0665:\u0660\u0665:\u0660\u0665")]
    // The decimal separator is a text after AM/PM, as for the other parts of a date.
    [TestCase("de-DE", "TEXT(0.75,\"AM/PM, hh:mm\")", "PM, 06:00")]
    [TestCase("de-DE", "TEXT(0.75,\"A/P,\")", "P,")]
    // Only the result of the region English (South Africa) is recorded.
    [TestCase("en-US", "TEXT(0.75,\"h:mm A/P\")", "6:00 P")]
    [TestCase("en-GB", "TEXT(0.75,\"h:mm A/P\")", "6:00 P")]
    [TestCase("en-ZA", "TEXT(0.75,\"h A/P\")", "18 A/P")]
    [TestCase("en-US", "TEXT(0.75,\"AM/PM. hh:mm\")", "PM. 06:00")]
    [TestCase("tr-TR", "TEXT(0.7504,\"s:d AM/PM aa d\")", "6:0 \u00D6S 01 0")]
    // Each part rounds to the same second, also if the minute is the only part of the time.
    [TestCase("tr-TR", "TEXT(46022.999999,\"gg.aa.yyyy dd\")", "01.01.2026 00")]
    [TestCase("de-DE", "TEXT(46022.999999,\"mm TT.MM.JJJJ\")", "00 01.01.2026")]
    // The format has the first character that is usually the mark of a part.
    [TestCase("tr-TR", "TEXT(45000.5,\"\uE000aa\")", "\uE00003")]
    [TestCase("en-US", "TEXT(5,\"[>1e]0\")", "#VALUE!")]
    // A space before the currency symbol is a text, also if the symbol is in brackets.
    [TestCase("fr-FR", "TEXT(1234567,\"# ##0 [$\u20AC-40C]\")", "1\u202F234\u202F567 \u20AC")]
    [TestCase("de-DE", "TEXT(46000.75,\"[h]:mm MM.JJJJ\")", "1104018:00 12.2025")]
    [TestCase("en-US", "TEXT(46000.75,\"hh:mm mm/yyyy\")", "18:00 12/2025")]
    // A full-width character has the meaning of the ASCII character. In quotes, it is a text.
    [TestCase("ja-JP", "TEXT(1234567,\"\uFF03,\uFF03\uFF03\uFF10\")", "1,234,567")]
    [TestCase("ja-JP", "TEXT(1234.5,\"\uFF03\uFF0C\uFF03\uFF03\uFF10\uFF0E\uFF10\uFF10\"\"\uFF10\"\"\")", "1,234.50\uFF10")]
    [TestCase("ja-JP", "TEXT(0.5,\"[mm]:ss.\uFF10\")", "720:00.0")]
    [TestCase("de-DE", "TEXT(1234.5,\"\uFF03.\uFF03\uFF03\uFF10,\uFF10\")", "1.234,5")]
    [TestCase("fr-FR", "TEXT(46000,\"j/m/a\")", "9/12/25")]
    [TestCase("da-DK", "TEXT(46000.75,\"dd-mm-\u00E5\u00E5\u00E5\u00E5 tt:mm\")", "09-12-2025 18:00")]
    [TestCase("nn-NO", "TEXT(46000.75,\"dd.mm.\u00E5\u00E5\u00E5\u00E5 tt:mm\")", "09.12.2025 18:00")]
    // A time in brackets is a part of a date for the separators after it.
    [TestCase("ja-JP", "TEXT(0.5,\"[mm].ss\")", "720.00")]
    [TestCase("ja-JP", "TEXT(0.5,\"[m]:ss\")", "720:00")]
    [TestCase("de-DE", "TEXT(0.5,\"[mm],ss\")", "720,00")]
    [TestCase("de-DE", "TEXT(0.5,\"[mm]:ss,0\")", "720:00,0")]
    [TestCase("de-DE", "TEXT(0.5,\"[MM]/ss\")", "720/00")]
    [TestCase("de-DE", "TEXT(0.75,\"hh:mm,0\")", "18:00,0")]
    // The time of the operating system keeps the condition of the section.
    [TestCase("de-DE", "TEXT(2,\"[<1][$-F400]h:mm:ss;0\")", "2")]
    [TestCase("de-DE", "TEXT(0.75,\"[<1,5][$-F400]h:mm:ss;0\")", "18:00:00")]
    [TestCase("de-DE", "TEXT(5,\"0 m\")", "#VALUE!")]
    // The letters are from the documentation of Microsoft for the function TEXT.
    [TestCase("de-CH", "TEXT(0.378472222222222,\"HH:MM\")", "09:05")]
    [TestCase("de-DE", "TEXT(46000.75,\"TT.MM.JJJJ hh:mm\")", "09.12.2025 18:00")]
    [TestCase("fi-FI", "TEXT(1.5,\"[t]:mm\")", "36:00")]
    [TestCase("de-DE", "TEXT(0.5245,\"m\")", "35")]
    [TestCase("de-DE", "TEXT(0.50347222,\"m\")", "5")]
    [TestCase("de-DE", "TEXT(0.99999,\"m:ss\")", "59:59")]
    [TestCase("de-DE", "TEXT(1.5,\"[h]:mm:ss,00\")", "36:00:00,00")]
    [TestCase("de-DE", "TEXT(2,\"[>1,5]0,0;0\")", "2,0")]
    [TestCase("pt-BR", "TEXT(45901,\"mmm/aa\")", "set./25")]
    [TestCase("pt-PT", "TEXT(46332,\"dd/mm/aaaa\")", "06/11/2026")]
    [TestCase("es-MX", "TEXT(46284,\"dd/mm/aaaa\")", "19/09/2026")]
    [TestCase("es-ES", "TEXT(46284,\"yyyy\")", "yyyy")]
    [TestCase("es-CO", "TEXT(46284,\"yyyy\")&TEXT(46284,\"aaaa\")", "20262026")]
    [TestCase("it-IT", "TEXT(46284,\"gg/mm/aaaa\")", "19/09/2026")]
    [TestCase("pl-PL", "TEXT(45831,\"d.mm.rrrr\")", "23.06.2025")]
    [TestCase("cs-CZ", "TEXT(46000,\"dd.mm.rrrr\")", "09.12.2025")]
    [TestCase("sv-SE", "TEXT(42522,\"\u00C5\u00C5\u00C5\u00C5-MM\")", "2016-06")]
    [TestCase("nl-NL", "TEXT(46000.75,\"dd-mm-jjjj uu:mm\")", "09-12-2025 18:00")]
    [TestCase("fi-FI", "TEXT(46000.75,\"p.k.vvvv\")", "9.12.2025")]
    [TestCase("fi-FI", "TEXT(46000.7548,\"t:mm:ss\")", "18:06:55")]
    [TestCase("fi-FI", "TEXT(46000.7548,\"tt:mm k/vv\")", "18:06 12/25")]
    [TestCase("hu-HU", "TEXT(46000.75,\"\u00E9\u00E9\u00E9\u00E9.hh.nn \u00F3\u00F3:pp\")", "2025.12.09 18:00")]
    [TestCase("ru-RU", "TEXT(46000.75,\"\u0414\u0414.\u041C\u041C.\u0413\u0413\u0413\u0413 \u0447\u0447:\u043C\u043C\")", "09.12.2025 18:00")]
    [TestCase("da-DK", "TEXT(9.807,\"0,00\")", "9,81")]
    [TestCase("nb-NO", "TEXT(46000,\"dd.mm.\u00E5\u00E5\u00E5\u00E5\")", "09.12.2025")]
    [Issue("359")]
    public void Format_has_the_documented_letters_of_the_language(string culture, string formula, string expected)
    {
        Assert.AreEqual(expected, Evaluate(culture, formula));
    }

    // A check workbook has these results of Excel for Windows with an English display language.
    [TestCase("fi-FI", "TEXT(46000.75,\"h:mm\")", "h:00")]
    [TestCase("fi-FI", "TEXT(46000.75,\"d.m.yyyy h:mm\")", "d.0.yyyy h:00")]
    [TestCase("fi-FI", "TEXT(46000.75,\"[$-409]h:mm\")", "h:00")]
    [TestCase("fi-FI", "TEXT(46000.75,\"[$-fi-FI]h:mm\")", "h:00")]
    [TestCase("fi-FI", "TEXT(46000.75,\"[$-40B]d.m.yyyy h:mm\")", "d.0.yyyy h:00")]
    [TestCase("fi-FI", "TEXT(46000.75,\"[$-410]h:mm:ss\")", "h:00:00")]
    [TestCase("fi-FI", "TEXT(46000.75,\"d/m/yyyy h:mm:ss\")", "#VALUE!")]
    [TestCase("fi-FI", "TEXT(46000.75,\"[$-407]d/m/yyyy h:mm\")", "#VALUE!")]
    [TestCase("fi-FI", "TEXT(0.75,\"[h]:mm\")", "#VALUE!")]
    [TestCase("fi-FI", "TEXT(46000.75,\"[$-F400]h:mm:ss AM/PM\")", "18.00.00")] // Only the text of a time needs a colon.
    [TestCase("fi-FI", "DOLLAR(5)", "5,00 \u20AC")]
    [TestCase("ja-JP", "DOLLAR(5)", "\u00A55.00")]
    [TestCase("ja-JP", "TEXT(46000.75,\"h:mm\")", "18:00")]
    [Issue("453")]
    public void Region_has_the_recorded_results(string culture, string formula, string expected)
    {
        Assert.AreEqual(expected, Evaluate(culture, formula));
    }

    // The results are not recorded. The rules are those of the recorded formats.
    [TestCase("ja-JP", "TEXT(46000,\"[$-411]ge.m.d\")", "R7.12.9")]
    [TestCase("zh-TW", "TEXT(46000,\"e.m.d\")", "2025.12.9")]
    [TestCase("zh-CN", "TEXT(46000,\"aaa.m.d\")", "\u5468\u4E8C.12.9")]
    [TestCase("es-MX", "TEXT(46284,\"aaaa.mm.dd\")", "2026.09.19")]
    [TestCase("fr-CA", "TEXT(46000,\"aaaa/mm/jj\")", "2025/12/09")]
    [TestCase("de-DE", "TEXT(46000,\"JJJJ/MM/TT\")", "2025/12/09")]
    [TestCase("ja-JP", "TEXT(1.25/86400,\"[ss].00\")", "01.25")]
    [TestCase("de-DE", "TEXT(1.25/86400,\"[ss],00\")", "01,25")]
    [TestCase("fi-FI", "TEXT(1.25/86400,\"[S],0\")", "1,3")]
    [TestCase("de-DE", "TEXT(\"abc\",\"0;0;0;m\")", "#VALUE!")]
    [TestCase("de-DE", "TEXT(\"abc\",\"m\")", "abc")]
    [TestCase("de-DE", "TEXT(\"abc\",\"0;0;0;@m\")", "#VALUE!")]
    [TestCase("tr-TR", "TEXT(\"abc\",\"0;0;0;a\")", "#VALUE!")]
    [TestCase("en-US", "TEXT(\"abc\",\"0;0;0;m\")", "#VALUE!")]
    [Issue("359")]
    public void Each_part_of_a_date_has_the_same_rules(string culture, string formula, string expected)
    {
        Assert.AreEqual(expected, Evaluate(culture, formula));
    }

    // The recorded results of Excel from DnaCalc/DnaCalc. A date has no digit, except the fraction of a second.
    [TestCase(44927.75, "0 aaa", "#VALUE!")]
    [TestCase(44927.75, "aaa 0", "#VALUE!")]
    [TestCase(44927.75, "0 AAAA", "#VALUE!")]
    [TestCase(44927.75, "# aaa", "#VALUE!")]
    [TestCase(44927.75, "? aaa", "#VALUE!")]
    [TestCase(44927.75, "[$-407]0 aaa", "#VALUE!")]
    [TestCase(44927.75, "[$-411]aaaa 0", "#VALUE!")]
    [TestCase(44927.75, "0 mmm", "#VALUE!")]
    [TestCase(44927.75, "aaa \"0\"", "Sun 0")]
    [TestCase(44927.75, "[$-411]aaa ss.00", "\u65E5 00.00")]
    [TestCase(44927.75, "[$-407]0;aaa", "44928")]
    [TestCase(44927.75, "aaa_0", "Sun ")]
    [TestCase(44927.75, "aaa*0", "Sun")]
    [TestCase(44927.75, "aaa\\0", "Sun0")]
    [TestCase(44927.75, "0;0 aaa", "#VALUE!")]
    [TestCase(44927.75, "0;aaa 0", "#VALUE!")]
    [TestCase(44927.75, "aaa \"?\"", "Sun ?")]
    [TestCase(44927.75, "ddd 0", "#VALUE!")]
    [TestCase(44927.75, "[$-407]mmmm #", "#VALUE!")]
    [TestCase(44927.75, "hh:mm.0", "18:00.0")]
    [TestCase(44927.75, "aaa 1", "#VALUE!")]
    [TestCase(44927.75, "aaa 0E+00", "#VALUE!")]
    [TestCase(44927.75, "0;0;0;0 aaa", "#VALUE!")]
    [TestCase(44927.75, "aaa \"1\"", "Sun 1")]
    [TestCase(44927.75, "aaa 2024", "#VALUE!")]
    [TestCase(44927.75, "aaa 0.00", "#VALUE!")]
    [TestCase(44927.75, "aaa ss.01", "#VALUE!")]
    [TestCase(44927.75, "aaa ss.0", "Sun 00.0")]
    [TestCase(44927.75, "0 aaa;0", "#VALUE!")]
    [TestCase(44927.75, "[$-407]mmm 1", "#VALUE!")]
    [TestCase(44927.75, "ddd 1", "#VALUE!")]
    [TestCase(1.25, "0 ?/2x??z4y", "#VALUE!")]
    [TestCase(1.25, "dd 0", "#VALUE!")]
    [TestCase(1.25, "yyyy1", "#VALUE!")]
    [TestCase(1.25, "0 h", "#VALUE!")]
    [TestCase(1.25, "0;0 bb", "#VALUE!")]
    [TestCase(1.25, "[$-407]0 m", "#VALUE!")]
    [TestCase(1.25, "hh:mm.0", "06:00.0")]
    [TestCase(1.25, "0;0;0;yyyy", "#VALUE!")]
    [TestCase(0.004, "Y.0000", "#VALUE!")]
    [TestCase(45000.5, "B1yyyy-mm-dd", "2023-03-15")]
    [TestCase(45000.5, "B2yyyy-mm-dd", "1444-08-23")]
    // These results are not recorded.
    [TestCase(0.004, "ss.000", "45.600")]
    [TestCase(0.75, "0 AM/PM", "1 PM")]
    [TestCase(0.5, "hh\\.0", "#VALUE!")]
    [TestCase(0.5, "\\b1yyyy", "#VALUE!")]
    [Issue("359")]
    public void Format_of_a_date_has_no_digit(double number, string format, string expected)
    {
        var formula = FormattableString.Invariant($"TEXT({number},\"{format.Replace("\"", "\"\"")}\")");
        Assert.AreEqual(expected, Evaluate("en-US", formula));
    }

    // The recorded results of Excel for a region with English letters and other separators, from DnaCalc/DnaCalc.
    [TestCase(".", " ", "TEXT(1234.5,\"0,00\")", "12,35")]
    [TestCase(".", " ", "TEXT(1234567.891,\"# ##0,00\")", "1 234 5,68")]
    [TestCase(".", " ", "TEXT(1234567.891,\"#,##0.00\")", "1234,567.89")]
    [TestCase(",", ".", "TEXT(1234567.891,\"#.##0,00\")", "1.234.567,89")]
    [TestCase(",", ".", "TEXT(1234.5,\"#,##0.00\")", "1234,5000")]
    [TestCase(".", "'", "TEXT(1234567.891,\"#,##0.00\")", "1234,567.89")]
    [Issue("359")]
    public void Format_has_the_separators_of_the_settings(string decimalSeparator, string groupSeparator, string formula, string expected)
    {
        var culture = (CultureInfo)CultureInfo.GetCultureInfo("en-US").Clone();
        culture.NumberFormat.NumberDecimalSeparator = decimalSeparator;
        culture.NumberFormat.NumberGroupSeparator = groupSeparator;
        Assert.AreEqual(expected, Evaluate(culture, formula));
    }

    // The recorded results of Excel for a space as the group separator, from DnaCalc/DnaCalc.
    [TestCase("TEXT(1454693.5,\"00 -0.0,0\")", "145469-3.5,0")]
    [TestCase("TEXT(-48282,\"0##0 ,0\")", "-4828,2")]
    [TestCase("TEXT(3241914.6,\"## x####.0\")", "324x1914.6")]
    [TestCase("TEXT(-7149421,\"# 0##x ##0\")", "-7 149 x 421")]
    [TestCase("TEXT(1.5,\"0 ?/?\")", "#VALUE!")]
    [TestCase("TEXT(4136822.7,\"#0# - ##0\")", "4136- 823")]
    [TestCase("TEXT(1234.5678,\"0 .\")", "1.")]
    [TestCase("TEXT(1234567.891,\"0 ,0\")", "123456,8")]
    [TestCase("TEXT(1234567.891,\".0 a\")", "1234.6a")]
    [TestCase("TEXT(44927.75,\"0 \"\"aaa\"\"\")", "45aaa")]
    [TestCase("TEXT(44927.75,\"0 Aaa\")", "45Aaa")]
    [TestCase("TEXT(1234567.891,\"#,##0\")", "1234,568")]
    [TestCase("TEXT(2.5,\"0\"\" \"\"?/?\")", "2 1/2")]
    [Issue("359")]
    public void Space_after_a_digit_is_the_group_separator(string formula, string expected)
    {
        var culture = (CultureInfo)CultureInfo.GetCultureInfo("en-US").Clone();
        culture.NumberFormat.NumberGroupSeparator = " ";
        Assert.AreEqual(expected, Evaluate(culture, formula));
    }

    // Excel shows the long date or the time for the first four formats. The other formats are not recorded.
    [TestCase("TEXT(45000.75,\"[$-1F800]dddd\")", "Wednesday, March 15, 2023")]
    [TestCase("TEXT(45000.75,\"[$-F800]0\")", "Wednesday, March 15, 2023")]
    [TestCase("TEXT(45000.75,\"\"\"a\"\"[$-F800]dddd\")", "Wednesday, March 15, 2023")]
    [TestCase("TEXT(45000.75,\"[$-F400]0.00\")", "6:00:00 PM")]
    [TestCase("TEXT(45000.75,\"[$-F800]@\")", "45000.75")]
    [TestCase("TEXT(45000.75,\"[$-x-sysdate]dddd\")", "Wednesday, March 15, 2023")]
    [TestCase("TEXT(45000.75,\"[$-x-systime]0\")", "6:00:00 PM")]
    [TestCase("TEXT(45000.75,\"[$-F800]\")", "Wednesday, March 15, 2023")]
    [TestCase("TEXT(-46000.25,\"[$-F800];[$-F400]\")", "#VALUE!")]
    [TestCase("TEXT(45000.75,\"[$-F800]0 mmm\")", "#VALUE!")]
    [Issue("359")]
    public void Language_can_select_the_pattern_of_the_operating_system(string formula, string expected)
    {
        Assert.AreEqual(expected, Evaluate(CultureInfo.GetCultureInfo("en-US"), formula));
    }

    // Only the first result is recorded.
    [TestCase("TEXT(0,\" e-\")", " 1900-")]
    [TestCase("TEXT(45000,\"e-mm\")", "2023-03")]
    [Issue("359")]
    public void Small_letter_e_before_a_sign_is_the_year(string formula, string expected)
    {
        Assert.AreEqual(expected, Evaluate(CultureInfo.GetCultureInfo("en-US"), formula));
    }

    // These results are not recorded.
    [TestCase("TEXT(5,\"[$EUR ]0\")", "EUR 5")]
    [TestCase("TEXT(5,\"[Red ]0\")", "5")]
    [Issue("359")]
    public void Currency_symbol_keeps_the_space_at_its_end(string formula, string expected)
    {
        Assert.AreEqual(expected, Evaluate(CultureInfo.GetCultureInfo("en-US"), formula));
    }

    // Excel shows the long date and the time of the operating system, so the letters after the mark have no effect.
    [TestCase("de-DE", "[$-F800]TTTT, T. MMMM JJJJ", "[$-F800]TTTT")]
    [TestCase("de-CH", "[$-F800]TTTT, T. MMMM JJJJ", "[$-F800]TTTT")]
    [TestCase("fi-FI", "[$-F800]pppp p. kkkk vvvv", "[$-F800]pppp")]
    [TestCase("nl-NL", "[$-F400]uu:mm:ss", "[$-F400]u")]
    [Issue("359")]
    public void Letters_after_a_mark_of_the_operating_system_have_no_effect(string culture, string format, string otherFormat)
    {
        var text = Evaluate(culture, $"TEXT(46000.75,\"{format}\")");
        Assert.AreEqual(Evaluate(culture, $"TEXT(46000.75,\"{otherFormat}\")"), text);
        StringAssert.Contains(format.Contains("F800") ? "2025" : "18", text);
    }

    // Excel does not know the English letters in these languages.
    [TestCase("de-DE", "TEXT(-1,\"yyyy/m/d\")", "#VALUE!")]
    [TestCase("nl-NL", "TEXT(-1,\"h:mm:ss\")", "-h:00:00")]
    // The results of the next formats are not recorded. The sign is the same as for the other parts.
    [TestCase("de-DE", "TEXT(-1.25,\"mm\")", "-00")]
    // The sign follows the rules for the sections in English.
    [TestCase("de-DE", "TEXT(-1.25,\"mm;@\")", "-00")]
    [TestCase("en-US", "TEXT(-1.25,\"dd;@\")", "-02")]
    [TestCase("de-DE", "TEXT(-1.25,\"[<5]mm;0\")", "-00")]
    [TestCase("en-US", "TEXT(-1.25,\"[<5]dd;0\")", "-02")]
    [TestCase("de-DE", "TEXT(-1.25,\"[<0]mm\")", "00")]
    [TestCase("en-US", "TEXT(-1.25,\"[<0]dd\")", "02")]
    [TestCase("de-DE", "TEXT(-1.25,\"0;mm\")", "00")]
    [TestCase("de-DE", "TEXT(-1.25,\"h:mm\")", "-6:00")]
    // The time rounds to a day that Excel does not have.
    [TestCase("en-US", "TEXT(2957003.99999999,\"h:mm\")", "#VALUE!")]
    [TestCase("en-US", "TEXT(-2957003.99999999,\"h:mm\")", "#VALUE!")]
    [TestCase("en-US", "TEXT(-2957003.99999999,\"h:mm;General\")", "2957004")]
    [Issue("359")]
    public void Format_of_a_negative_date_has_the_letters_of_the_language(string culture, string formula, string expected)
    {
        Assert.AreEqual(expected, Evaluate(culture, formula, use1904DateSystem: true));
    }

    private static string Evaluate(string culture, string formula, bool use1904DateSystem = false)
    {
        return Evaluate(CultureInfo.GetCultureInfo(culture), formula, use1904DateSystem);
    }

    private static string Evaluate(CultureInfo culture, string formula, bool use1904DateSystem = false)
    {
        var current = CultureInfo.CurrentCulture;
        CultureInfo.CurrentCulture = culture;
        try
        {
            using var wb = new XLWorkbook { Use1904DateSystem = use1904DateSystem };
            return wb.AddWorksheet().Evaluate(formula).ToString(CultureInfo.InvariantCulture);
        }
        finally
        {
            CultureInfo.CurrentCulture = current;
        }
    }

    // Excel has fewer digits for an exponent of 99 or more, and it does not write a very small number.
    [TestCase(1.23456789012345E+98, "1.23456789012345E+98")]
    [TestCase(1.23456789012345E+99, "1.2345678901235E+99")]
    [TestCase(1.23456789012345E-98, "1.23456789012345E-98")]
    [TestCase(1.23456789012345E-99, "1.2345678901235E-99")]
    [TestCase(1.23456789012345E+200, "1.2345678901235E+200")]
    [TestCase(9.99999999999999E+99, "1E+100")]
    [TestCase(2E-313, "0")]
    [TestCase(-2E-313, "-0")]
    public void Text_of_number_has_exponent_as_in_Excel(double number, string expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = number;
        ws.Cell("A2").FormulaA1 = "A1&\"\"";
        Assert.AreEqual(expected, ws.Cell("A2").Value);
    }

    // In French, a is the letter of the year. Only Japanese has an era. The era without its year is not recorded.
    [TestCase("ja-JP", "ggg", "\u4EE4\u548C")]
    [TestCase("en-US", "ggg", "")]
    [TestCase("fr-FR", "aa", "24")]
    [TestCase("es-ES", "aaaa", "2024")]
    [TestCase("de-DE", "aaaa", "Montag")]
    public void Letter_of_year_depends_on_language(string culture, string format, string expected)
    {
        Assert.AreEqual(expected, TextFormat.TryCreate(format, CultureInfo.GetCultureInfo(culture)).Format(45383d, CultureInfo.GetCultureInfo(culture), use1904DateSystem: false));
    }

    // The results for en-US are recorded in the repository DnaCalc/DnaCalc.
    [TestCase("en-US", "TEXT(2958465+0.999994213,\"[$-407]mmmm\")", "#VALUE!")]
    [TestCase("en-US", "TEXT(0.004,\"m.0\")", "5.6")]
    [TestCase("en-US", "TEXT(\"a\",\"b1@\")", "a")]
    [TestCase("en-US", "TEXT(1.25,\"./0\")", "5./4")]
    [TestCase("en-US", "TEXT(-0.1,\"\")", "-")]
    [TestCase("en-US", "TEXT(0.1,\"\")", "")]
    // The other results are not recorded. They have the rules of the recorded results.
    [TestCase("en-US", "TEXT(5,\" \")", " ")]
    [TestCase("en-US", "TEXT(-5,\" \")", "- ")]
    [TestCase("en-US", "TEXT(42,\"[Red]*-\")", "")]
    [TestCase("en-US", "TEXT(42,\"*-[Red]\")", "")]
    [TestCase("en-US", "TEXT(0,\"[=0]*-;0.00\")", "")]
    [TestCase("en-US", "TEXT(\"a\",\"0;0;0;[Red]*-\")", "")]
    [TestCase("en-US", "TEXT(42,\"[Red]*-0\")", "42")]
    [TestCase("en-US", "TEXT(30/24,\"*-[h]\")", "30")]
    [TestCase("en-US", "TEXT(5.25,\"#,##0 AM/PM\")", "5 AM")]
    [TestCase("en-US", "TEXT(1234567.25,\"#,##0 AM/PM\")", "1,234,567 AM")]
    [TestCase("en-US", "TEXT(5,\"0 AM/PM,\")", "#VALUE!")]
    [TestCase("en-US", "TEXT(0.25,\"AM/PM, h\")", "AM, 6")]
    [TestCase("de-DE", "TEXT(5.25,\"#.##0 AM/PM\")", "5 AM")]
    [TestCase("de-DE", "TEXT(1234567.25,\"#.##0,0 AM/PM\")", "1.234.567,3 AM")]
    [TestCase("de-DE", "TEXT(5,\"0 AM/PM,\")", "#VALUE!")]
    // Beside AM/PM, a space is a text and not the group separator of French. If not, a number with AM/PM is always divided by 1,000.
    [TestCase("fr-FR", "TEXT(5,\"0 AM/PM \"\"x\"\"\")", "5 AM x")]
    [TestCase("fr-FR", "TEXT(5.25,\"0 AM/PM\")", "5 AM")]
    [TestCase("fr-FR", "TEXT(1234567.25,\"# ##0 AM/PM\")", "1\u202F234\u202F567 AM")]
    [TestCase("en-US", "TEXT(46022.999999,\"dd.mm.yyyy\")", "01.01.2026")]
    [TestCase("de-DE", "TEXT(0.004,\"m,0\")", "5,6")]
    [TestCase("de-DE", "TEXT(59.96/86400,\"mm:ss,000 ss,0\")", "00:59,960 59,9")]
    [TestCase("de-DE", "TEXT(0.75,\"hh:MM\")", "18:00")]
    [TestCase("de-DE", "TEXT(45000.75,\"TT.MM.JJJJ hh:mm\")", "15.03.2023 18:00")]
    [TestCase("de-DE", "TEXT(45000.75,\"MM mm\")", "03 00")]
    [TestCase("de-DE", "TEXT(45000.75,\"MM ss\")", "00 00")]
    [TestCase("de-DE", "TEXT(45000.75,\"hh MMMM mm\")", "18 M\u00E4rz 00")]
    [TestCase("tr-TR", "TEXT(46022.9999999,\"aa.yyyy,0\")", "01.2026,0")]
    [TestCase("en-US", "TEXT(12,\"[DBNum1][$-804]0\")", "\u4E00\u4E8C")]
    [TestCase("en-US", "TEXT(5,\"\\\U0001F600_\U0001F6000\")", "\U0001F600 5")]
    [TestCase("en-US", "TEXT(5,\"*\")", "#VALUE!")]
    [TestCase("en-US", "TEXT(45000,\"d*-d\")", "1515")]
    [TestCase("ja-JP", "TEXT(45000,\"ggge\")", "\u4EE4\u548C5")]
    [Issue("474")]
    public void Format_of_a_date_has_the_rules_of_excel(string culture, string formula, string expected)
    {
        Assert.AreEqual(expected, Evaluate(culture, formula));
    }

    // Excel accepts these formats.
    [TestCase("./0")]
    [TestCase("34/ Z3014")]
    [TestCase(".5X32a/5")]
    // The format has 32 parts, and this is the limit of Excel. The rule is from the repository DnaCalc/DnaCalc.
    [TestCase("0x0x0x0x0x0x0x0x0x0x0x0x0x0x0x/0")]
    [Issue("474")]
    public void Format_with_a_slash_is_valid(string format)
    {
        Assert.IsNotNull(TextFormat.TryCreate(format, CultureInfo.InvariantCulture));
    }

    // A number below 2.2250738585072014E-308 is zero, but it selects the section of the format. Its exponent is -1. The repository
    // DnaCalc/DnaCalc has this rule from recorded results. The exact formulas are not recorded.
    [TestCase(2E-309, "0.00", "0.00")]
    [TestCase(-2E-309, "0.00", "0.00")]
    [TestCase(2E-309, "0.00E+00", "0.00E-01")]
    [TestCase(2E-309, "0;(0);\"z\"", "0")]
    [TestCase(-2E-309, "0;(0);\"z\"", "(0)")]
    [TestCase(9E-310, "0;(0);\"z\"", "z")]
    [TestCase(-9E-310, "0E+0;(0E+0)", "(0E+0)")]
    [TestCase(1.7976931348623157E+308, "0.00E+00", "1.80E+308")]
    public void Format_shows_zero_for_very_small_number(double number, string format, string expected)
    {
        var culture = CultureInfo.GetCultureInfo("en-US");
        Assert.AreEqual(expected, TextFormat.TryCreate(format, culture).Format(number, culture, use1904DateSystem: false));
    }

    private static void AssertValue(string text, string culture, double? expected)
    {
        var actual = ScalarValue.TextToNumber(text, CultureInfo.GetCultureInfo(culture), TimeProvider.System, use1904DateSystem: false);
        var isNumber = actual.TryPickT0(out var number, out _);
        Assert.AreEqual(expected is not null, isNumber, text);
        if (expected is not null)
            Assert.That(number, Is.EqualTo(expected.Value).Within(Math.Max(Tolerance, Math.Abs(expected.Value) * 1e-14)), text);
    }
}
