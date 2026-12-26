using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using ClosedXML.Excel;
using ClosedXML.Extensions;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

/// <summary>
/// Results for arguments near a limit or out of a limit.
/// </summary>
[TestFixture]
[Issue("379")]
public class ArgumentLimitTests
{
    /// <summary>
    /// Each line has a formula, the result that Excel gave for it, and the values of the cells <c>A1</c>, <c>B1</c> and so on.
    /// The results are from the project DnaCalc.
    /// </summary>
    [TestCase("ADDRESS")]
    [TestCase("BIN2HEX")]
    [TestCase("BIN2OCT")]
    [TestCase("DATE")]
    [TestCase("DEC2BIN")]
    [TestCase("DEC2HEX")]
    [TestCase("DEC2OCT")]
    [TestCase("OCT2BIN")]
    [TestCase("OCT2HEX")]
    [TestCase("POWER")]
    [TestCase("SECOND")]
    [TestCase("TIME")]
    [TestCase("_xlfn.BASE")]
    public void Results_are_the_recorded_results_of_Excel(string function)
    {
        using var stream = TestHelper.GetStreamFromResource(TestHelper.GetResourcePath(@"Other\Formulas\ArgumentLimits.txt"));
        using var reader = new StreamReader(stream);
        var count = 0;
        var differences = new List<string>();
        while (reader.ReadLine() is { } line)
        {
            var items = line.Split('\t');
            var formula = items[0];
            if (!formula.StartsWith(function + "(", StringComparison.Ordinal))
                continue;

            count++;
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            for (var i = 2; i < items.Length; ++i)
                ws.Cell(1, i - 1).Value = GetValue(items[i]);

            var expected = items[1].StartsWith('"') ? items[1][1..^1] : GetValue(items[1]);
            var actual = ws.Evaluate(formula);
            if (!actual.Equals(expected))
                differences.Add($"{line}: {actual}");
        }

        Assert.That(count, Is.GreaterThan(0));
        Assert.That(differences, Is.Empty);
    }

    // Recorded results of Excel.
    [TestCase("MATCH(2,A1:A6,0.5)", 4)] // Only the sign of the match type has an effect
    [TestCase("MATCH(2,A1:A6,-0.5)", XLError.NoValueAvailable)]
    [TestCase("XMATCH(2.5,A1:A6,-0.5)", 2)] // The match mode is the next lower number
    [TestCase("XMATCH(2,A1:A6,-1.5)", XLError.IncompatibleValue)]
    [TestCase("XMATCH(2,{3,2,2,2,1},,-2)", 4)] // The last one of the equal items
    [TestCase("XMATCH(3,B1:B6,0,-2)", 4)]
    [TestCase("XMATCH(2.5,C1:C4,-1,-2)", 3)] // C2 is blank
    [TestCase("LOOKUP(2,{1,2;3,4;5,6},{10,20,30})", 10)]
    [TestCase("LOOKUP(2,A1:A3,A1:B3)", XLError.NoValueAvailable)]
    [TestCase("LOOKUP(4,{1;2;3;4;5},D1)", 40)] // A single cell has the direction of a row
    [TestCase("LOOKUP(4,{1;2;3;4;5},D1:D2)", "D4")]
    [TestCase("LOOKUP(4,{1;2;3;4;5},D1:E1)", 40)]
    [TestCase("LOOKUP(4,{1;2;3;4;5},D1048575:D1048576)", 0)] // There are no cells after the last row
    public void Search_has_the_rules_of_Excel(string formula, object expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new[] { 1, 2, 2, 2, 3, 5 });
        ws.Cell("B1").InsertData(new[] { 5, 4, 3, 3, 2, 1 });
        ws.Cell("C1").InsertData(new object[] { 3, Blank.Value, 2, 1 });
        ws.Cell("D1").InsertData(new object[] { 10, 20, 30, 40 }, true);
        ws.Cell("D4").Value = "D4";

        Assert.AreEqual(expected, ws.Evaluate(formula));
    }

    [TestCase("MATCH(#,A1:A2,0)", XLError.IncompatibleValue)]
    [TestCase("LOOKUP(#,A1:A2)", XLError.IncompatibleValue)]
    [TestCase("VLOOKUP(#,A1:A2,1,FALSE)", XLError.IncompatibleValue)]
    [TestCase("HLOOKUP(#,A1:A2,1,FALSE)", XLError.IncompatibleValue)]
    [TestCase("COUNTIF(A1:A2,#)", XLError.IncompatibleValue)]
    [TestCase("COUNTIFS(A1:A2,\"*\",A1:A2,#)", XLError.IncompatibleValue)]
    [TestCase("SUMIF(A1:A2,#)", XLError.IncompatibleValue)]
    [TestCase("SUMIFS(B1:B2,A1:A2,#)", XLError.IncompatibleValue)]
    [TestCase("AVERAGEIF(A1:A2,#,B1:B2)", XLError.IncompatibleValue)]
    [TestCase("AVERAGEIFS(B1:B2,A1:A2,#)", XLError.IncompatibleValue)]
    [TestCase("INDIRECT(#)", XLError.IncompatibleValue)]
    public void Text_has_a_limit_of_255_characters(string formula, XLError expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = new string('a', 256);

        Assert.AreEqual(expected, ws.Evaluate(formula.Replace("#", "REPT(\"a\",256)")));
        Assert.AreNotEqual(expected, ws.Evaluate(formula.Replace("#", "REPT(\"a\",255)")));
    }

    // Without a wildcard, a ~ is a usual character.
    [TestCase("COUNTIF(A1:A5,\"a~b\")", 1)]
    [TestCase("COUNTIF(A1:A5,\"<>a~b\")", 4)]
    [TestCase("COUNTIF(A1:A5,\"a~~b\")", 0)]
    [TestCase("COUNTIF(A1:A5,\"a~~b*\")", 1)]
    [TestCase("COUNTIF(A1:A5,\"a~b*\")", 1)] // The ~ before a different character has no effect
    [TestCase("COUNTIF(A1:A5,\"~?\")", 1)]
    [TestCase("COUNTIF(A1:A5,\"a~*\")", 1)]
    public void Tilde_in_a_criterion_is_an_escape_only_with_a_wildcard(string formula, int expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new[] { "a~b", "ab", "?", "a*", "x" });

        Assert.AreEqual(expected, ws.Evaluate(formula));
    }

    // Recorded results of Excel. Each sheet has a different number in A1.
    [TestCase("A01", 1)]
    [TestCase("$A$01", 1)]
    [TestCase("Sheet1!A001", 1)]
    [TestCase("A1 ", 1)]
    [TestCase("A1\n", 1)]
    [TestCase("Sheet1! A1", 1)]
    [TestCase("1x!A1", 2)]
    [TestCase("'a;b'!A1", 3)]
    [TestCase("a.b!A1", 4)]
    [TestCase("é!A1", 5)]
    [TestCase("'TRUE'!A1", 6)]
    [TestCase("a;b!A1", XLError.CellReference)]
    [TestCase("TRUE!A1", XLError.CellReference)]
    [TestCase("true!A1", XLError.CellReference)]
    [TestCase(".x!A1", XLError.CellReference)]
    [TestCase("€!A1", XLError.CellReference)]
    [TestCase(" A1", XLError.CellReference)]
    [TestCase("=A1", XLError.CellReference)]
    [TestCase("(A1)", XLError.CellReference)]
    [TestCase("A1\t", XLError.CellReference)]
    [TestCase("A1\r", XLError.CellReference)]
    [TestCase("A1\u00A0", XLError.CellReference)]
    [TestCase("[1]Sheet1!A1", XLError.CellReference)]
    [TestCase("[]Sheet1!A1", XLError.CellReference)]
    [TestCase("[Book.xlsx]Sheet1!A1", XLError.CellReference)] // The workbook has no file name
    public void Indirect_accepts_only_the_text_of_a_reference(string text, object expected)
    {
        using var wb = new XLWorkbook();
        var number = 0;
        foreach (var name in new[] { "Sheet1", "1x", "a;b", "a.b", "é", "TRUE", ".x", "€" })
            wb.AddWorksheet(name).Cell("A1").Value = ++number;

        var ws = wb.Worksheet(1);
        ws.Cell("B1").Value = ToCellText(text);

        Assert.AreEqual(expected, ws.Evaluate("INDIRECT(B1)"));
    }

    [TestCase("[Book1.xlsx]Sheet1!A1", 1)]
    [TestCase("[BOOK1.XLSX]sheet1!$A$1", 1)]
    [TestCase("'[Book1.xlsx]My sheet'!A1", 2)]
    [TestCase("[Book2.xlsx]Sheet1!A1", XLError.CellReference)]
    [TestCase("[Book1.xlsx]A1", XLError.CellReference)]
    public void Indirect_accepts_the_name_of_the_own_workbook(string text, object expected)
    {
        var folder = Directory.CreateTempSubdirectory();
        var path = Path.Combine(folder.FullName, "Book1.xlsx");
        try
        {
            using var wb = new XLWorkbook();
            wb.AddWorksheet("Sheet1").Cell("A1").Value = 1;
            wb.AddWorksheet("My sheet").Cell("A1").Value = 2;
            wb.SaveAs(path);

            Assert.AreEqual(expected, wb.Worksheet(1).Evaluate($"INDIRECT(\"{text}\")"));
        }
        finally
        {
            folder.Delete(true);
        }
    }

    /// <summary>
    /// A cell does not keep the first apostrophe of a text.
    /// </summary>
    private static string ToCellText(string text) => text.StartsWith('\'') ? "'" + text : text;

    private static XLCellValue GetValue(string text)
    {
        if (text.Length == 0)
            return Blank.Value;

        if (text[0] == '"')
            return ToCellText(text[1..^1]);

        if (text is "TRUE" or "FALSE")
            return text == "TRUE";

        return XLErrorParser.TryParseError(text, out var error) ? error : double.Parse(text, CultureInfo.InvariantCulture);
    }
}
