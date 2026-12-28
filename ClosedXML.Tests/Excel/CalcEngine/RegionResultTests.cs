using System;
using System.Globalization;
using ClosedXML.Excel;
using ClosedXML.Excel.CalcEngine.Functions;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

[TestFixture]
public class RegionResultTests
{
    // The recorded results of Excel for the regions of Windows in the repository DnaCalc/DnaCalc.
    [TestCase("en-US", "ARRAYTOTEXT({1.5,2.5;3,4},1)", "{1.5,2.5;3,4}")]
    [TestCase("en-US", "VALUETOTEXT(1.5,1)", "1.5")]
    [TestCase("en-US", "COUNTIF(A3:A4,\"\u20AC5\")", "0")]
    [TestCase("en-US", "ARRAYTOTEXT({1.5,2;3,4})", "1.5, 2, 3, 4")]
    [TestCase("en-US", "ARRAYTOTEXT({\"a\"\"b\",TRUE;3,4},1)", "{\"a\"\"b\",TRUE;3,4}")]
    [TestCase("en-US", "VALUETOTEXT(\"a\",1)", "\"a\"")]
    [TestCase("en-US", "FORMULATEXT(A1)", "=SUM(1.5,{1.5,2;3,4})")]
    [TestCase("en-US", "FORMULATEXT(A2)", "=TEXT(1.5,\"0.00\")")]
    [TestCase("en-US", "SEARCH(\"i\",\"XI\")", "2")]
    [TestCase("en-US", "SEARCH(\"\u0131\",\"XI\")", "#VALUE!")]
    [TestCase("en-US", "VALUE(\"22:30:15,5\")", "#VALUE!")]
    [TestCase("en-US", "VALUE(\"22:30:15.5\")", "0.9376793981481482")]
    [TestCase("en-GB", "ARRAYTOTEXT({1.5,2.5;3,4},1)", "{1.5,2.5;3,4}")]
    [TestCase("en-GB", "VALUETOTEXT(1.5,1)", "1.5")]
    [TestCase("en-GB", "COUNTIF(A3:A4,\"\u20AC5\")", "0")]
    [TestCase("en-GB", "ARRAYTOTEXT({1.5,2;3,4})", "1.5, 2, 3, 4")]
    [TestCase("en-GB", "ARRAYTOTEXT({\"a\"\"b\",TRUE;3,4},1)", "{\"a\"\"b\",TRUE;3,4}")]
    [TestCase("en-GB", "VALUETOTEXT(\"a\",1)", "\"a\"")]
    [TestCase("en-GB", "FORMULATEXT(A1)", "=SUM(1.5,{1.5,2;3,4})")]
    [TestCase("en-GB", "FORMULATEXT(A2)", "=TEXT(1.5,\"0.00\")")]
    [TestCase("en-GB", "SEARCH(\"i\",\"XI\")", "2")]
    [TestCase("en-GB", "SEARCH(\"\u0131\",\"XI\")", "#VALUE!")]
    [TestCase("en-GB", "VALUE(\"22:30:15,5\")", "#VALUE!")]
    [TestCase("en-GB", "VALUE(\"22:30:15.5\")", "0.9376793981481482")]
    [TestCase("en-IN", "ARRAYTOTEXT({1.5,2.5;3,4},1)", "{1.5,2.5;3,4}")]
    [TestCase("en-IN", "VALUETOTEXT(1.5,1)", "1.5")]
    [TestCase("en-IN", "COUNTIF(A3:A4,\"\u20AC5\")", "0")]
    [TestCase("en-IN", "ARRAYTOTEXT({1.5,2;3,4})", "1.5, 2, 3, 4")]
    [TestCase("en-IN", "ARRAYTOTEXT({\"a\"\"b\",TRUE;3,4},1)", "{\"a\"\"b\",TRUE;3,4}")]
    [TestCase("en-IN", "VALUETOTEXT(\"a\",1)", "\"a\"")]
    [TestCase("en-IN", "FORMULATEXT(A1)", "=SUM(1.5,{1.5,2;3,4})")]
    [TestCase("en-IN", "FORMULATEXT(A2)", "=TEXT(1.5,\"0.00\")")]
    [TestCase("en-IN", "SEARCH(\"i\",\"XI\")", "2")]
    [TestCase("en-IN", "SEARCH(\"\u0131\",\"XI\")", "#VALUE!")]
    [TestCase("en-IN", "VALUE(\"22:30:15,5\")", "#VALUE!")]
    [TestCase("en-IN", "VALUE(\"22:30:15.5\")", "0.9376793981481482")]
    [TestCase("en-ZA", "ARRAYTOTEXT({1.5,2.5;3,4},1)", "{1.5,2.5;3,4}")]
    [TestCase("en-ZA", "VALUETOTEXT(1.5,1)", "1.5")]
    [TestCase("en-ZA", "COUNTIF(A3:A4,\"\u20AC5\")", "0")]
    [TestCase("en-ZA", "ARRAYTOTEXT({1.5,2;3,4})", "1.5, 2, 3, 4")]
    [TestCase("en-ZA", "ARRAYTOTEXT({\"a\"\"b\",TRUE;3,4},1)", "{\"a\"\"b\",TRUE;3,4}")]
    [TestCase("en-ZA", "VALUETOTEXT(\"a\",1)", "\"a\"")]
    [TestCase("en-ZA", "FORMULATEXT(A1)", "=SUM(1.5,{1.5,2;3,4})")]
    [TestCase("en-ZA", "FORMULATEXT(A2)", "=TEXT(1.5,\"0.00\")")]
    [TestCase("en-ZA", "SEARCH(\"i\",\"XI\")", "2")]
    [TestCase("en-ZA", "SEARCH(\"\u0131\",\"XI\")", "#VALUE!")]
    [TestCase("en-ZA", "VALUE(\"22:30:15,5\")", "#VALUE!")]
    [TestCase("en-ZA", "VALUE(\"22:30:15.5\")", "0.9376793981481482")]
    [TestCase("ja-JP", "ARRAYTOTEXT({1.5,2.5;3,4},1)", "{1.5,2.5;3,4}")]
    [TestCase("ja-JP", "VALUETOTEXT(1.5,1)", "1.5")]
    [TestCase("ja-JP", "COUNTIF(A3:A4,\"\u20AC5\")", "0")]
    [TestCase("ja-JP", "ARRAYTOTEXT({1.5,2;3,4})", "1.5, 2, 3, 4")]
    [TestCase("ja-JP", "ARRAYTOTEXT({\"a\"\"b\",TRUE;3,4},1)", "{\"a\"\"b\",TRUE;3,4}")]
    [TestCase("ja-JP", "VALUETOTEXT(\"a\",1)", "\"a\"")]
    [TestCase("ja-JP", "FORMULATEXT(A1)", "=SUM(1.5,{1.5,2;3,4})")]
    [TestCase("ja-JP", "FORMULATEXT(A2)", "=TEXT(1.5,\"0.00\")")]
    [TestCase("ja-JP", "SEARCH(\"i\",\"XI\")", "2")]
    [TestCase("ja-JP", "SEARCH(\"\u0131\",\"XI\")", "#VALUE!")]
    [TestCase("ja-JP", "VALUE(\"22:30:15,5\")", "#VALUE!")]
    [TestCase("ja-JP", "VALUE(\"22:30:15.5\")", "0.9376793981481482")]
    [TestCase("de-CH", "ARRAYTOTEXT({1.5,2.5;3,4},1)", "{1.5,2.5;3,4}")]
    [TestCase("de-CH", "VALUETOTEXT(1.5,1)", "1.5")]
    [TestCase("de-CH", "COUNTIF(A3:A4,\"\u20AC5\")", "0")]
    [TestCase("de-CH", "ARRAYTOTEXT({1.5,2;3,4})", "1.5; 2; 3; 4")]
    [TestCase("de-CH", "ARRAYTOTEXT({\"a\"\"b\",TRUE;3,4},1)", "{\"a\"\"b\",TRUE;3,4}")]
    [TestCase("de-CH", "VALUETOTEXT(\"a\",1)", "\"a\"")]
    [TestCase("de-CH", "FORMULATEXT(A1)", "=SUM(1.5;{1.5,2;3,4})")]
    [TestCase("de-CH", "FORMULATEXT(A2)", "=TEXT(1.5;\"0.00\")")]
    [TestCase("de-CH", "SEARCH(\"i\",\"XI\")", "2")]
    [TestCase("de-CH", "SEARCH(\"\u0131\",\"XI\")", "#VALUE!")]
    [TestCase("de-CH", "VALUE(\"22:30:15,5\")", "#VALUE!")]
    [TestCase("de-CH", "VALUE(\"22:30:15.5\")", "#VALUE!")]
    [TestCase("de-DE", "ARRAYTOTEXT({1.5,2.5;3,4},1)", "{1,5\\2,5;3\\4}")]
    [TestCase("de-DE", "VALUETOTEXT(1.5,1)", "1,5")]
    [TestCase("de-DE", "COUNTIF(A3:A4,\"\u20AC5\")", "0")]
    [TestCase("de-DE", "ARRAYTOTEXT({1.5,2;3,4})", "1,5; 2; 3; 4")]
    [TestCase("de-DE", "ARRAYTOTEXT({\"a\"\"b\",TRUE;3,4},1)", "{\"a\"\"b\"\\TRUE;3\\4}")]
    [TestCase("de-DE", "VALUETOTEXT(\"a\",1)", "\"a\"")]
    [TestCase("de-DE", "FORMULATEXT(A1)", "=SUM(1,5;{1,5\\2;3\\4})")]
    [TestCase("de-DE", "FORMULATEXT(A2)", "=TEXT(1,5;\"0.00\")")]
    [TestCase("de-DE", "SEARCH(\"i\",\"XI\")", "2")]
    [TestCase("de-DE", "SEARCH(\"\u0131\",\"XI\")", "#VALUE!")]
    [TestCase("de-DE", "VALUE(\"22:30:15,5\")", "0.9376793981481482")]
    [TestCase("de-DE", "VALUE(\"22:30:15.5\")", "#VALUE!")]
    [TestCase("fr-FR", "ARRAYTOTEXT({1.5,2.5;3,4},1)", "{1,5\\2,5;3\\4}")]
    [TestCase("fr-FR", "VALUETOTEXT(1.5,1)", "1,5")]
    [TestCase("fr-FR", "COUNTIF(A3:A4,\"\u20AC5\")", "0")]
    [TestCase("fr-FR", "ARRAYTOTEXT({1.5,2;3,4})", "1,5; 2; 3; 4")]
    [TestCase("fr-FR", "ARRAYTOTEXT({\"a\"\"b\",TRUE;3,4},1)", "{\"a\"\"b\"\\TRUE;3\\4}")]
    [TestCase("fr-FR", "VALUETOTEXT(\"a\",1)", "\"a\"")]
    [TestCase("fr-FR", "FORMULATEXT(A1)", "=SUM(1,5;{1,5\\2;3\\4})")]
    [TestCase("fr-FR", "FORMULATEXT(A2)", "=TEXT(1,5;\"0.00\")")]
    [TestCase("fr-FR", "SEARCH(\"i\",\"XI\")", "2")]
    [TestCase("fr-FR", "SEARCH(\"\u0131\",\"XI\")", "#VALUE!")]
    [TestCase("fr-FR", "VALUE(\"22:30:15,5\")", "0.9376793981481482")]
    [TestCase("fr-FR", "VALUE(\"22:30:15.5\")", "#VALUE!")]
    [TestCase("tr-TR", "ARRAYTOTEXT({1.5,2.5;3,4},1)", "{1,5\\2,5;3\\4}")]
    [TestCase("tr-TR", "VALUETOTEXT(1.5,1)", "1,5")]
    [TestCase("tr-TR", "COUNTIF(A3:A4,\"\u20AC5\")", "0")]
    [TestCase("tr-TR", "ARRAYTOTEXT({1.5,2;3,4})", "1,5; 2; 3; 4")]
    [TestCase("tr-TR", "ARRAYTOTEXT({\"a\"\"b\",TRUE;3,4},1)", "{\"a\"\"b\"\\TRUE;3\\4}")]
    [TestCase("tr-TR", "VALUETOTEXT(\"a\",1)", "\"a\"")]
    [TestCase("tr-TR", "FORMULATEXT(A1)", "=SUM(1,5;{1,5\\2;3\\4})")]
    [TestCase("tr-TR", "FORMULATEXT(A2)", "=TEXT(1,5;\"0.00\")")]
    [TestCase("tr-TR", "SEARCH(\"i\",\"XI\")", "#VALUE!")]
    [TestCase("tr-TR", "SEARCH(\"\u0131\",\"XI\")", "2")]
    [TestCase("tr-TR", "VALUE(\"22:30:15,5\")", "0.9376793981481482")]
    [TestCase("tr-TR", "VALUE(\"22:30:15.5\")", "#VALUE!")]
    [Issue("453")]
    public void Result_has_the_separators_and_the_letters_of_the_culture(string culture, string formula, string expected)
    {
        var current = CultureInfo.CurrentCulture;
        CultureInfo.CurrentCulture = culture == "en-ZA" ? NumberAndDateTextTests.CreateSouthAfrica() : CultureInfo.GetCultureInfo(culture);
        try
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").FormulaA1 = "SUM(1.5,{1.5,2;3,4})";
            ws.Cell("A2").FormulaA1 = "TEXT(1.5,\"0.00\")";
            ws.Cell("A3").InsertData(new[] { 5, 6 });
            Assert.AreEqual(expected, ws.Evaluate(formula).ToString(CultureInfo.InvariantCulture));
        }
        finally
        {
            CultureInfo.CurrentCulture = current;
        }
    }

    [TestCase("{=SUM(A1:A2,.5)}", "{=SUM(A1:A2;,5)}")]
    [TestCase("=STDEV.S(1.5,_x.1,$A$1)", "=STDEV.S(1,5;_x.1;$A$1)")]
    [TestCase("=IF(A1,\"1.5,\"\"2.5\",'1.5,a'!A1)", "=IF(A1;\"1.5,\"\"2.5\";'1.5,a'!A1)")]
    [TestCase("=SUM(T[1.5,a],T[[#This Row],[b,'].5]])", "=SUM(T[1.5,a];T[[#This Row];[b,'].5]])")]
    [TestCase("=[1.5]A!A1+1.5E+30", "=[1.5]A!A1+1,5E+30")]
    [TestCase("=SUM(1:.3)", "=SUM(1:.3)")]
    [TestCase("=SUM(1.:3,1.5)", "=SUM(1.:3;1,5)")]
    [TestCase("=SUM('My Sheet'!1.:.3)", "=SUM('My Sheet'!1.:.3)")]
    [TestCase("=SUM($1.:.$3,A1.:.A10)", "=SUM($1.:.$3;A1.:.A10)")]
    [TestCase("=\"a,1.5", "=\"a,1.5")]
    [TestCase("=T[a,1.5", "=T[a,1.5")]
    [TestCase("=\u0E17\u0E35\u0E48.5+u\u0308.5+1.5", "=\u0E17\u0E35\u0E48.5+u\u0308.5+1,5")]
    [TestCase("=Plan\u20131.5*2.5", "=Plan\u20131.5*2,5")]
    [TestCase("=\u58F2\u4E0A\u30FB1.5!A1+1.5", "=\u58F2\u4E0A\u30FB1.5!A1+1,5")]
    [TestCase("=\u00A77.1*2.5", "=\u00A77.1*2,5")]
    [TestCase("=\u00BC.5+\u00B0C.5+_a.5+\\a.5+1.5", "=\u00BC.5+\u00B0C.5+_a.5+\\a.5+1,5")]
    [TestCase("=\U00020000.5+a\U00020000.5", "=\U00020000.5+a\U00020000.5")]
    [Issue("453")]
    public void Names_and_texts_in_a_formula_do_not_change(string formula, string expected)
    {
        Assert.AreEqual(expected, LocalFormulaText.FromFileText(formula, CultureInfo.GetCultureInfo("de-DE")));
    }

    // The repository DnaCalc/DnaCalc has the recorded results of Excel for the regions. The result for en-CH is from a check workbook.
    [TestCase("en-ZA", "G")]
    [TestCase("en-CH", "D1")]
    [TestCase("de-CH", "D1")]
    [TestCase("de-DE", "D1")]
    [TestCase("fr-FR", "D1")]
    [TestCase("tr-TR", "D1")]
    // The documentation of CELL has this result for the format of the United States.
    [TestCase("en-US", "D4")]
    // These results are not recorded. They have the rule of the recorded results.
    [TestCase("en-GB", "D1")]
    [TestCase("en-IN", "D1")]
    [TestCase("ja-JP", "G")]
    [TestCase("bg-BG", "D1")]
    [Issue("453")]
    public void Cell_function_has_the_code_of_the_short_date_of_the_region(string culture, string expected)
    {
        var current = CultureInfo.CurrentCulture;
        CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture);
        try
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").Style.NumberFormat.NumberFormatId = 14;
            ws.Cell("A2").Style.NumberFormat.Format = "m/d/yyyy";
            ws.Cell("A3").Style.NumberFormat.Format = "dd/mm/yyyy";
            Assert.AreEqual(expected, ws.Evaluate("CELL(\"format\",A1)"));

            // The symbol of .NET for the yen depends on the data of the system. This result is not recorded.
            if (culture == "ja-JP")
            {
                ws.Cell("A5").Style.NumberFormat.Format = "\"\u00A5\"#,##0";
                Assert.AreEqual("C0", ws.Evaluate("CELL(\"format\",A5)"));
            }

            // Only the result of the number format 22 for en-ZA is recorded.
            ws.Cell("A4").Style.NumberFormat.NumberFormatId = 22;
            Assert.AreEqual(expected, ws.Evaluate("CELL(\"format\",A4)"));

            // Excel for Windows with the region en-CH has these results. A format of the user does not depend on the region.
            Assert.AreEqual("D4", ws.Evaluate("CELL(\"format\",A2)"));
            Assert.AreEqual("D1", ws.Evaluate("CELL(\"format\",A3)"));
        }
        finally
        {
            CultureInfo.CurrentCulture = current;
        }
    }

    // These results are not recorded.
    [TestCase("de-DE", "COUNTIF(A1:A2,\"5 \u20AC\")", "1")]
    [TestCase("fr-FR", "COUNTIF(A1:A2,\">4 \u20AC\")", "1")]
    [TestCase("nl-NL", "COUNTIF(A1:A2,\"\u20AC 5\")", "1")]
    [TestCase("nl-NL", "COUNTIF(A1:A2,\"5 \u20AC\")", "0")]
    [TestCase("nl-NL", "COUNTIF(A1:A2,\">-\u20AC 5\")", "1")]
    [TestCase("nl-NL", "COUNTIF(A1:A2,\">(\u20AC 5)\")", "1")]
    [TestCase("de-DE", "COUNTIF(A1:A2,\">-\u20AC 5\")", "0")]
    [TestCase("nl-NL", "DCOUNT(C1:C2,1,D1:D2)", "1")]
    [TestCase("de-DE", "DCOUNT(C1:C2,1,D1:D2)", "0")]
    [TestCase("en-US", "COUNTIF(A1:A2,\"5 \u20AC\")", "0")]
    [TestCase("az", "SEARCH(\"i\",\"XI\")", "#VALUE!")]
    [Issue("453")]
    public void Function_has_the_rules_of_the_recorded_regions(string culture, string formula, string expected)
    {
        var current = CultureInfo.CurrentCulture;
        CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture);
        try
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").Value = 5;
            ws.Range("C1:D1").Value = "Price";
            ws.Cell("C2").Value = 5;
            ws.Cell("D2").Value = "\u20AC 5";
            Assert.AreEqual(expected, ws.Evaluate(formula).ToString(CultureInfo.InvariantCulture));
        }
        finally
        {
            CultureInfo.CurrentCulture = current;
        }
    }

    // The results are not recorded. The minus sign of these cultures in .NET is not only a hyphen.
    [TestCase("sv-SE", "VALUETOTEXT(-1.5,1)", "-1,5")]
    [TestCase("sv-SE", "VALUETOTEXT(-1.5E-20,1)", "-1,5E-20")]
    [TestCase("sv-SE", "ARRAYTOTEXT({-1.5,2},1)", "{-1,5\\2}")]
    [TestCase("he-IL", "VALUETOTEXT(-1.5,1)", "-1.5")]
    [TestCase("he-IL", "-1.5&\"\"", "-1.5")]
    [TestCase("he-IL", "A1&\"\"", "-0")]
    [TestCase("sv-SE", "FIXED(-1.5)", "-1,50")]
    [TestCase("he-IL", "FIXED(-1234.5,1,TRUE)", "-1234.5")]
    [TestCase("sv-SE", "DOLLAR(-1.5)", "-1,50 kr")]
    [TestCase("sv-SE", "TEXT(-1.5,\"0,0\")", "-1,5")]
    [TestCase("he-IL", "TEXT(-1.5,\"0.0\")", "-1.5")]
    [TestCase("he-IL", "TEXT(0.00015,\"0.0E+00\")", "1.5E-04")]
    [TestCase("en-US", "TEXT(-1.5,\"[$-40D]0.0\")", "-1.5")]
    [TestCase("he-IL", "(-1.5&\"\")*1", "-1.5")]
    [TestCase("sv-SE", "(-1.5&\"\")*1", "-1.5")]
    [Issue("453")]
    public void Text_of_a_negative_number_has_a_hyphen(string culture, string formula, string expected)
    {
        var current = CultureInfo.CurrentCulture;
        CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture);
        try
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").Value = -1E-310;
            Assert.AreEqual(expected, ws.Evaluate(formula).ToString(CultureInfo.InvariantCulture));
        }
        finally
        {
            CultureInfo.CurrentCulture = current;
        }
    }

    [Test]
    [Issue("453")]
    public void Text_of_a_time_has_the_decimal_separator_of_a_number()
    {
        // Some cultures of .NET have a different separator for a currency, e.g. fr-CH. The test sets it.
        var culture = (CultureInfo)CultureInfo.GetCultureInfo("fr-FR").Clone();
        culture.NumberFormat.CurrencyDecimalSeparator = ".";
        XLCellValue time = new TimeSpan(0, 12, 14, 50, 453);
        Assert.AreEqual("12:14:50,453", time.ToString(culture));
        Assert.IsTrue(((XLCellValue)time.ToString(culture)).TryConvert(out TimeSpan converted, culture));
        Assert.AreEqual(new TimeSpan(0, 12, 14, 50, 453), converted);
    }

    [Test]
    [Issue("453")]
    public void Conversion_of_a_text_refuses_a_point_in_a_time_if_a_date_can_have_points()
    {
        var culture = CultureInfo.GetCultureInfo("de-CH");
        XLCellValue time = new TimeSpan(12, 12, 14, 50, 453);
        Assert.AreEqual("300:14:50.453", time.ToString(culture));
        Assert.IsFalse(((XLCellValue)time.ToString(culture)).TryConvert(out TimeSpan _, culture));
        Assert.IsTrue(((XLCellValue)"300:14:50").TryConvert(out TimeSpan converted, culture));
        Assert.AreEqual(new TimeSpan(12, 12, 14, 50), converted);
    }

    // The recorded results of Excel for Mac are from libraz/formulon. A date in these cultures can have points.
    [TestCase("ko-KR", "VALUE(\"2026/1/2 1:30:00.5\")", 46024.0625)]
    [TestCase("de-DE", "VALUE(\"2026/1/2 1:30:00.5\")", 46024.0625)]
    [TestCase("ru-RU", "VALUE(\"2026/1/2 1:30:00.5\")", 46024.0625)]
    [TestCase("ko-KR", "TIMEVALUE(\"2026/1/2 23:59:59.9999\")", 86399 / 86400d)]
    [TestCase("de-DE", "TIMEVALUE(\"2026/1/2 23:59:59.9999\")", 86399 / 86400d)]
    [TestCase("ko-KR", "DATEVALUE(\"2026/1/1 23:59:59.9999\")", 46023)]
    [TestCase("de-DE", "DATEVALUE(\"2026/1/1 23:59:59.9999\")", 46023)]
    [TestCase("ja-JP", "DATEVALUE(\"2026/1/1 23:59:59.9999\")", 46024)]
    [TestCase("ko-KR", "IFERROR(VALUE(\"1:30:00.0004\"),-1)", -1)]
    [TestCase("fr-FR", "IFERROR(VALUE(\"2026/1/2 1:30:00.5\"),-1)", -1)]
    // These results are recorded only for a Swiss computer with English names. The next test has them.
    [TestCase("de-CH", "VALUE(\"2026/1/2 1:30:00.5\")", 46024.0625)]
    [TestCase("de-CH", "VALUE(\"2026/1/2 1:30.5\")", 46024.0625)]
    [TestCase("de-CH", "IFERROR(VALUE(\"1:30:00.5 2026/1/2\"),-1)", -1)]
    [TestCase("de-CH", "VALUE(\"1:30:00 2026/1/2\")", 46024.0625)]
    [TestCase("sk-SK", "IFERROR(VALUE(\"2026/1/2 1:30:00.5\"),-1)", -1)]
    [TestCase("ko-KR", "VALUE(\"2026/1/2 1:30:00.\")", 46024.0625)]
    [Issue("453")]
    public void Point_after_a_time_beside_a_date_is_not_a_decimal_separator(string culture, string formula, double expected)
    {
        var current = CultureInfo.CurrentCulture;
        CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture);
        try
        {
            using var wb = new XLWorkbook();
            Assert.AreEqual(expected, (double)wb.AddWorksheet().Evaluate(formula), 1E-9);
        }
        finally
        {
            CultureInfo.CurrentCulture = current;
        }
    }

    // Excel 16 for Windows gave the results on a Swiss computer. It has English names, the decimal separator "." and the date
    // separator "/". English (Switzerland) has the date separator "." without the change of the user.
    [TestCase("IFERROR(VALUE(\"22:30:15.5\"),-1)", -1)]
    [TestCase("IFERROR(VALUE(\"22:30:15,5\"),-1)", -1)]
    [TestCase("VALUE(\"2026/1/2 1:30:00.5\")", 46024.0625)]
    [TestCase("VALUE(\"2026/1/2 1:30:00.\")", 46024.0625)]
    [TestCase("IFERROR(VALUE(\"1:30:00.5 2026/1/2\"),-1)", -1)]
    [TestCase("VALUE(\"2026/1/2 1:30.5\")", 46024.0625)]
    [Issue("453")]
    public void Changed_separator_of_a_date_does_not_change_the_reading_of_a_time(string formula, double expected)
    {
        var swiss = (CultureInfo)CultureInfo.GetCultureInfo("en-CH").Clone();
        Assert.AreEqual(".", swiss.DateTimeFormat.DateSeparator);
        swiss.DateTimeFormat.ShortDatePattern = "dd/MM/yyyy";
        swiss.DateTimeFormat.DateSeparator = "/";
        var current = CultureInfo.CurrentCulture;
        CultureInfo.CurrentCulture = swiss;
        try
        {
            using var wb = new XLWorkbook();
            Assert.AreEqual(expected, (double)wb.AddWorksheet().Evaluate(formula), 1E-9);
        }
        finally
        {
            CultureInfo.CurrentCulture = current;
        }
    }

    [Test]
    [Issue("453")]
    public void Separator_of_the_arguments_is_not_the_decimal_separator()
    {
        var culture = (CultureInfo)CultureInfo.GetCultureInfo("de-DE").Clone();
        culture.TextInfo.ListSeparator = ",";
        Assert.AreEqual("=SUM(1,5;2)", LocalFormulaText.FromFileText("=SUM(1.5,2)", culture));
    }
}
