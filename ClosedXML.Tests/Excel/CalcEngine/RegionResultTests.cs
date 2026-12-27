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
        CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture);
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
    [Issue("453")]
    public void Names_and_texts_in_a_formula_do_not_change(string formula, string expected)
    {
        Assert.AreEqual(expected, LocalFormulaText.FromFileText(formula, CultureInfo.GetCultureInfo("de-DE")));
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
