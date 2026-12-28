using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Threading;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

[TestFixture]
[SetCulture("en-US")]
[Issue("20")]
public class TextDelimiterFunctionTests
{
    // The examples of the Microsoft pages of the functions.
    [TestCase("TEXTBEFORE(\"Little Red Riding Hood's red hood\",\"Red\")", "Little ")]
    [TestCase("TEXTBEFORE(\"Little red Riding Hood's red hood\",\"red\")", "Little ")]
    [TestCase("TEXTBEFORE(\"Little red Riding Hood's red hood\",\"Red\")", "#N/A")]
    [TestCase("TEXTBEFORE(\"Little red Riding Hood's red hood\",\"red\",2)", "Little red Riding Hood's ")]
    [TestCase("TEXTBEFORE(\"Little red Riding Hood's red hood\",\"red\",-2)", "Little ")]
    [TestCase("TEXTBEFORE(\"Little red Riding Hood's red hood\",\"Red\",,1)", "Little ")]
    [TestCase("TEXTBEFORE(\"Marcus Aurelius\",\" \",,,1)", "Marcus")]
    [TestCase("TEXTBEFORE(\"Socrates\",\" \",,,0)", "#N/A")]
    [TestCase("TEXTBEFORE(\"Socrates\",\" \",,,1)", "Socrates")]
    [TestCase("TEXTAFTER(\"Little Red Riding Hood's red hood\",\"Red\")", " Riding Hood's red hood")]
    [TestCase("TEXTAFTER(\"Little red Riding Hood's red hood\",\"red\",2)", " hood")]
    [TestCase("TEXTAFTER(\"Little red Riding Hood's red hood\",\"red\",-2)", " Riding Hood's red hood")]
    [TestCase("TEXTAFTER(\"Socrates\",\" \",,,1)", "")]
    [TestCase("TEXTAFTER(\"Immanuel Kant\",\" \",,,1)", "Kant")]
    [TestCase("TEXTSPLIT(\"Dakota Lennon Sanchez\",\" \")", "Dakota|Lennon|Sanchez")]
    [TestCase("TEXTSPLIT(\"To be or not to be\",\" \")", "To|be|or|not|to|be")]
    [TestCase("TEXTSPLIT(\"1,2,3;4,5,6\",\",\",\";\")", "1|2|3;4|5|6")]
    [TestCase("TEXTSPLIT(\"Do. Or do not. There is no try. -Anonymous\",\".\")", "Do| Or do not| There is no try| -Anonymous")]
    [TestCase("TEXTSPLIT(\"Do. Or do not. There is no try. -Anonymous\",{\".\",\"-\"})", "Do| Or do not| There is no try| |Anonymous")]
    [TestCase("TEXTSPLIT(\"Do. Or do not. There is no try. -Anonymous\",{\".\",\"-\"},,TRUE)", "Do| Or do not| There is no try| |Anonymous")]
    [TestCase("TEXTSPLIT(\"Do. Or do not. There is no try. -Anonymous\",\" \",\".\",TRUE)", "Do|#N/A|#N/A|#N/A;Or|do|not|#N/A;There|is|no|try;-Anonymous|#N/A|#N/A|#N/A")]
    public void Result_is_same_as_in_documentation(string formula, string expected)
    {
        Assert.AreEqual(expected, Calculate(formula));
    }

    [TestCase("TEXTBEFORE(\"aaa\",\"aa\",-1)", "a")]
    [TestCase("TEXTAFTER(\"xabcd\",{\"a\",\"abc\"})", "d")]
    [TestCase("TEXTBEFORE(\"a-b-c\",\"-\",{1;2;-1})", "a;a-b;a-b")]
    [TestCase("TEXTBEFORE({\"a-b\",\"c+d\"},{\"-\",\"+\"})", "a|c")]
    [TestCase("TEXTBEFORE(\"abc\",\"x\",2,,1)", "#N/A")]
    [TestCase("TEXTBEFORE(\"abc\",\"b\",2,,1)", "abc")]
    [TestCase("TEXTBEFORE(\"abc\",\"b\",-2,,1)", "")]
    [TestCase("TEXTAFTER(\"abc\",\"b\",-2,,1)", "abc")]
    [TestCase("TEXTBEFORE(\"abc\",\"b\",0)", "#VALUE!")]
    [TestCase("TEXTBEFORE(\"abc\",\"b\",4)", "#VALUE!")]
    [TestCase("TEXTBEFORE(\"abc\",\"b\",,2)", "#VALUE!")]
    [TestCase("TEXTBEFORE(\"abc\",\"b\",,,2)", "#VALUE!")]
    [TestCase("TEXTBEFORE(\"abc\",\"x\",,,,7)", "7")]
    [TestCase("TEXTBEFORE(\"abc\",\"x\",,,,NA())", "#N/A")]
    [TestCase("TEXTBEFORE(\"abc\",\"\")", "")]
    [TestCase("TEXTAFTER(\"abc\",\"\")", "abc")]
    [TestCase("TEXTAFTER(\"\",\"a\")", "#N/A")]
    [TestCase("TEXTBEFORE(12.5,\".\")", "12")]
    [TestCase("TEXTBEFORE(TRUE,\"U\")", "TR")]
    [TestCase("TEXTBEFORE(1/0,\"a\")", "#DIV/0!")]
    [TestCase("TEXTBEFORE(\"abc\",NA())", "#N/A")]
    [TestCase("TEXTBEFORE(\"STRASSE\",\"s\",,1)", "")]
    [TestCase("TEXTBEFORE(\"a-b\",A2:A3)", "")]
    [TestCase("TEXTBEFORE(\"abc\",A:A)", "")]
    [TestCase("LEN(TEXTBEFORE(A1:A2,\"-\"))", "1;0")]
    [TestCase("TEXTSPLIT(\"a,,b;;c\",\",\",\";\",TRUE)", "a|b;c|#N/A")]
    [TestCase("TEXTSPLIT(\"a,,b;;c\",\",\",\";\")", "a||b;|#N/A|#N/A;c|#N/A|#N/A")]
    [TestCase("TEXTSPLIT(\"a,b;c\",\",\",\";\",,,\"-\")", "a|b;c|-")]
    [TestCase("TEXTSPLIT(\"axbXc\",\"x\",,,1)", "a|b|c")]
    [TestCase("TEXTSPLIT(\"axbXc\",\"x\",,,2)", "#VALUE!")]
    [TestCase("TEXTSPLIT(\"a-b\",,\"-\")", "a;b")]
    [TestCase("TEXTSPLIT(\"a-b\",\"\")", "#VALUE!")]
    [TestCase("TEXTSPLIT(\"a-b\",{\"-\",\"\"})", "#VALUE!")]
    [TestCase("TEXTSPLIT(\"a-b\",,)", "#VALUE!")]
    [TestCase("TEXTSPLIT(\"\",\"-\")", "#VALUE!")]
    [TestCase("TEXTSPLIT(1/0,\"-\")", "#DIV/0!")]
    [TestCase("TEXTSPLIT(\"---\",\"-\",,TRUE)", "#CALC!")]
    [TestCase("TEXTSPLIT({\"a-b\",\"c-d\"},\"-\")", "a|c")]
    [TestCase("SUM(--TEXTSPLIT(\"1,2;3,4\",\",\",\";\"))", "10")]
    [TestCase("COLUMNS(TEXTSPLIT(REPT(\",\",16383),\",\"))", "16384")]
    [TestCase("COLUMNS(TEXTSPLIT(REPT(\",\",16384),\",\"))", "#NUM!")]
    [TestCase("ROWS(TEXTSPLIT(REPT(\";\",32767),,\";\"))", "32768")]
    [TestCase("ROWS(TEXTSPLIT(REPT(\",\",16000)&REPT(\";\",16000),\",\",\";\"))", "#NUM!")]
    public void Function_gives_result(string formula, string expected)
    {
        Assert.AreEqual(expected, Calculate(formula));
    }

    // Only an Excel with the display language of a country with full-width characters changes the width.
    [TestCase("ASC(\"ＡＢＣ　１２\")", "ABC 12")]
    [TestCase("ASC(\"ガパ\")", "ｶﾞﾊﾟ")]
    [TestCase("DBCS(\"ABC 12\")", "ＡＢＣ　１２")]
    [TestCase("DBCS(\"ｶﾞﾊﾟｱ\")", "ガパア")]
    [TestCase("JIS(\"EXCEL\")", "ＥＸＣＥＬ")]
    [TestCase("DBCS(\"\\~\")", "￥～")]
    [TestCase("JIS(12)", "１２")]
    [TestCase("DBCS(\"漢é\")", "漢é")]
    [TestCase("DBCS(1/0)", "#DIV/0!")]
    [TestCase("LEN(ASC(REPT(\"ガ\",16383)))", "32766")]
    [TestCase("ASC(REPT(\"ガ\",16384))", "#VALUE!")]
    [SetUICulture("ja-JP")]
    public void Function_changes_the_width_in_a_japanese_excel(string formula, string expected)
    {
        Assert.AreEqual(expected, Calculate(formula));
    }

    // Excel 16 for Windows with the English display language has these results.
    [TestCase("DBCS(\"A1\")", "A1")]
    [TestCase("ASC(\"\uFF21\uFF11\")", "\uFF21\uFF11")]
    [TestCase("DBCS(\"\uFF76\uFF9E\")", "\uFF76\uFF9E")]
    [TestCase("ASC(\"\u30AC\")", "\u30AC")]
    [TestCase("LENB(\"\uFF41\")", "1")]
    [TestCase("LEFTB(\"\uFF41b\",1)", "\uFF41")]
    // The result is not recorded.
    [TestCase("JIS(\"A1\")", "A1")]
    [SetUICulture("en-US")]
    [Issue("453")]
    public void Function_does_not_change_the_width_in_an_english_excel(string formula, string expected)
    {
        Assert.AreEqual(expected, Calculate(formula));
    }

    // The allocated memory does not depend on the speed of the machine.
    [Test]
    public void Many_delimiters_need_little_memory()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(Enumerable.Range(0, 100000).Select(static x => $"a{x}-abcdefghijklmnopqrstuvwxyz"));
        ws.Cell("B1").FormulaA1 = "TEXTBEFORE(REPT(\"a\",1000)&\"99999-abcdefghijklmnopqrstuvwxyz\",A1:A100000)";
        var start = GC.GetAllocatedBytesForCurrentThread();
        Assert.AreEqual(new string('a', 999), ws.Cell("B1").Value);
        Assert.That(GC.GetAllocatedBytesForCurrentThread() - start, Is.LessThan(100_000_000));
    }

    [Test]
    public void Cancellation_stops_function()
    {
        using var cts = new CancellationTokenSource();
        using var wb = new XLWorkbook(new LoadOptions { CancellationToken = cts.Token });
        wb.AddWorksheet().Cell("A1").FormulaA1 = "SUM(LEN(TEXTBEFORE(REPT(\"a\",32000),\"a\",0*SEQUENCE(1048576,10)-31999)))";
        cts.CancelAfter(TimeSpan.FromMilliseconds(200));
        var watch = Stopwatch.StartNew();
        Assert.Throws<OperationCanceledException>(() => wb.RecalculateAllFormulas(new List<IXLCell>()));
        Assert.That(watch.Elapsed, Is.LessThan(TimeSpan.FromSeconds(20)));
    }

    [TestCase("TEXTBEFORE(A1,\"-\")", "_xlfn.TEXTBEFORE(A1,\"-\")", "a", "c")]
    [TestCase("TEXTAFTER(A1,\"-\")", "_xlfn.TEXTAFTER(A1,\"-\")", "b", "d-e")]
    [TestCase("TEXTSPLIT(A1,\"-\")", "_xlfn.TEXTSPLIT(A1,\"-\")", "a|b", "c|d|e")]
    [TestCase("DBCS(A1)", "DBCS(A1)", "ａ－ｂ", "ｃ－ｄ－ｅ")]
    [TestCase("JIS(A1)", "JIS(A1)", "ａ－ｂ", "ｃ－ｄ－ｅ")]
    [SetUICulture("ja-JP")]
    public void Formula_loads_and_changes_with_text(string formula, string stored, string before, string after)
    {
        using var stream = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = CreateSheet(wb);
            ws.Cell("K20").SetDynamicFormulaA1(formula);
            ws.Cell("H1").FormulaA1 = formula;
            Assert.AreEqual(stored, ws.Cell("H1").FormulaA1);
            wb.RecalculateAllFormulas();
            Assert.AreEqual(before, SpilledText.Get(ws, "K20"));
            wb.SaveAs(stream);
        }

        stream.Position = 0;
        using (var wb = new XLWorkbook(stream))
        {
            var ws = wb.Worksheet(1);
            Assert.AreEqual(stored, ws.Cell("K20").FormulaA1);
            Assert.AreEqual(stored, ws.Cell("H1").FormulaA1);
            ws.Cell("A1").Value = "c-d-e";
            wb.RecalculateDirtyFormulas();
            Assert.AreEqual(after, SpilledText.Get(ws, "K20"));
            Assert.AreEqual(after.Split('|')[0], ws.Cell("H1").Value);
        }
    }

    private static string Calculate(string formula)
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);
        ws.Cell("K20").SetDynamicFormulaA1(formula);
        ws.RecalculateAllFormulas();
        return SpilledText.Get(ws, "K20");
    }

    private static IXLWorksheet CreateSheet(XLWorkbook wb)
    {
        var ws = wb.AddWorksheet("Sheet1");
        ws.Cell("A1").Value = "a-b";
        ws.Cell("A2").Value = "-";
        return ws;
    }
}
