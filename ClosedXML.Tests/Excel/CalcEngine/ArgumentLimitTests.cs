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
    /// The results are from the project DnaCalc. The end of the file has the license of this project.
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
    [TestCase("XMATCH(0.3,{0.30000000000000004},0)", 1)]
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
    [TestCase("MAXIFS(B1:B2,A1:A2,#)", XLError.IncompatibleValue)]
    [TestCase("MINIFS(B1:B2,A1:A2,#)", XLError.IncompatibleValue)]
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
    [TestCase("!A1", XLError.CellReference)]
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

    // Excel accepts these characters without apostrophes, also if they are punctuation.
    [TestCase("売上・原価")]
    [TestCase("Plan–2024")]
    [TestCase("Plan—2024")]
    [TestCase("a、b")]
    [TestCase("a「b」")]
    [TestCase("a’b")]
    [TestCase("a€")]
    public void Indirect_and_address_accept_the_characters_of_excel_without_apostrophes(string sheetName)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet(sheetName);
        ws.Cell("A1").Value = 7;
        ws.Cell("B1").Value = $"{sheetName}!A1";

        Assert.AreEqual(7, ws.Evaluate("INDIRECT(B1)"));
        Assert.AreEqual($"{sheetName}!$A$1", ws.Evaluate($"ADDRESS(1,1,1,TRUE,\"{sheetName}\")"));
    }

    // A text after the last column or row is a name, also with a zero.
    [TestCase("YTD01", 1)]
    [TestCase("ytd1", 2)]
    [TestCase("Sheet1!YTD01", 1)]
    [TestCase("TAX09999999", 3)]
    [TestCase("XFD01", 4)]
    [TestCase("$XFD$001", 4)]
    [TestCase("Plan–Q01", 5)]
    [TestCase("Sheet1!Plan–Q01", 5)]
    [TestCase("Q01–Plan", 5)]
    [TestCase("売上・A01", 5)]
    [TestCase("A01💡", 5)]
    public void Indirect_removes_the_zeros_only_from_the_row_of_a_cell(string text, int expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        ws.Cell("A1").InsertData(new[] { 1, 2, 3 });
        ws.Cell("XFD1").Value = 4;
        ws.Cell("B1").Value = 5;
        foreach (var name in new[] { "Plan–Q01", "Q01–Plan", "売上・A01", "A01💡" })
            wb.DefinedNames.Add(name, "Sheet1!$B$1");

        wb.DefinedNames.Add("YTD01", "Sheet1!$A$1");
        wb.DefinedNames.Add("YTD1", "Sheet1!$A$2");
        wb.DefinedNames.Add("TAX09999999", "Sheet1!$A$3");

        Assert.AreEqual(expected, ws.Evaluate($"INDIRECT(\"{text}\")"));
    }

    [TestCase("T[Total!Q01]", 1)]
    [TestCase("T[Total!Q1]", 2)]
    [TestCase("T[[Total!Q01]:[Total!Q1]]", 3)]
    [TestCase("T[[#Data],[A01]]", 4)]
    [TestCase("'A01 B02'!A02:B0002", 3)]
    [TestCase("'it''s A01'!A02", 5)]
    public void Indirect_does_not_change_the_names_of_sheets_and_columns(string text, int expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("A01 B02");
        ws.Cell("A1").InsertData(new object[] { "Total!Q01", "Total!Q1", "A01", "A1" }, true);
        ws.Cell("A2").InsertData(new[] { 1, 2, 4, 8 }, true);
        ws.Range("A1:D2").CreateTable("T");
        wb.AddWorksheet("it's A01").Cell("A2").Value = 5;

        Assert.AreEqual(expected, ws.Evaluate($"SUM(INDIRECT(\"{text}\"))"));
    }

    // Excel reads one or more periods between two cells as a range, but the end ".R1C1" changes the rule.
    [TestCase("A1.B2", true)]
    [TestCase("A1..B2", true)]
    [TestCase("A1.B2.A1", true)]
    [TestCase("A1.B2.R1C2", true)]
    [TestCase("A1.B2..R1C1", true)]
    [TestCase("R1.R1C1", true)]
    [TestCase("C2.R1C1", true)]
    [TestCase("R1.R2C2", false)]
    [TestCase("R1..R1C1", false)]
    [TestCase("R1048577.R1C1", false)]
    [TestCase("C16385.R1C1", false)]
    public void Address_puts_a_sheet_name_in_apostrophes_if_it_is_a_reference(string name, bool hasApostrophes)
    {
        var expected = hasApostrophes ? $"'{name}'!$A$1" : $"{name}!$A$1";
        Assert.AreEqual(expected, XLWorkbook.EvaluateExpr($"ADDRESS(1,1,1,TRUE,\"{name}\")"));
    }

    // Excel 16 for Windows has these results. The arguments of REPT give the name, and the numbers are the length of the result.
    [TestCase("REPT(\"x\",245)", true, 258, "x!$XFD$1048576")]
    [TestCase("REPT(\"x\",246)", true, 252, "x!$XFD$")]
    [TestCase("REPT(\"x\",252)", true, 258, "x!$XFD$")]
    [TestCase("REPT(\"x\",253)", true, 258, "x!$XFD")]
    [TestCase("REPT(\"x\",254)", true, 258, "x!$XF")]
    [TestCase("REPT(\"x\",255)", true, 258, "x!$X")]
    [TestCase("REPT(\"x\",243)", false, 258, "x!R1048576C16384")]
    [TestCase("REPT(\"x\",244)", false, 254, "x!R1048576C")]
    [TestCase("REPT(\"x\",248)", false, 258, "x!R1048576C")]
    [TestCase("REPT(\"x\",249)", false, 258, "x!R1048576")]
    [TestCase("REPT(\"x\",250)", false, 258, "x!RC16384")]
    [TestCase("REPT(\"x\",251)", false, 254, "x!RC")]
    [TestCase("REPT(\"x\",255)", false, 258, "x!RC")]
    [TestCase("\"x \"&REPT(\"x\",242)", true, 252, "x'!$XFD$")]
    [TestCase("\"x \"&REPT(\"x\",250)", true, 258, "x'!$XF")]
    [TestCase("\"x \"&REPT(\"x\",252)", true, 258, "x'!$")]
    [TestCase("\"x \"&REPT(\"x\",246)", false, 258, "x'!RC16384")]
    [TestCase("\"x \"&REPT(\"x\",252)", false, 258, "x'!R")]
    [TestCase("\"x'\"&REPT(\"x\",238)", false, 258, "x'!R1048576C16384")]
    [TestCase("\"x'\"&REPT(\"x\",239)", false, 254, "x'!R1048576C")]
    [TestCase("\"x'\"&REPT(\"x\",251)", false, 258, "x'!R")]
    [TestCase("\"x'\"&REPT(\"x\",252)", false, 258, "x'!")]
    [TestCase("\"x'\"&REPT(\"x\",253)", false, 259, "x'!")]
    [TestCase("REPT(\"'\",124)", false, 258, "''!RC16384")]
    [TestCase("REPT(\"'\",127)", false, 258, "''!R")]
    [TestCase("REPT(\"'\",128)", false, 259, "''!")]
    [Issue("399")]
    public void Address_writes_only_the_characters_and_numbers_that_fit(string name, bool isA1, int length, string end)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").FormulaA1 = name;
        var result = ws.Evaluate($"ADDRESS(1048576,16384,1,{isA1},A1)").GetText();
        Assert.AreEqual(length, result.Length);
        Assert.That(result, Does.EndWith(end));
    }

    // Excel 16 for Windows has these results.
    [TestCase("REPT(\"x\",256)")]
    [TestCase("\"x \"&REPT(\"x\",254)")]
    [TestCase("\"x'\"&REPT(\"x\",254)")]
    [TestCase("REPT(\"'\",129)")]
    [Issue("399")]
    public void Address_refuses_a_name_that_is_too_long(string name)
    {
        Assert.AreEqual(XLError.IncompatibleValue, XLWorkbook.EvaluateExpr($"ADDRESS(1048576,16384,1,FALSE,{name})"));
    }

    // The results are not recorded. The brackets follow the rule for the other characters. A minus sign is a part of its number.
    [TestCase(236, "", "x!R[1048575]C[16383]")]
    [TestCase(239, "", "x!R[1048575]C[16383]")]
    [TestCase(240, "", "x!R[1048575]C[16383")]
    [TestCase(241, "", "x!R[1048575]C[]")]
    [TestCase(248, "", "x!R[1048575")]
    [TestCase(249, "", "x!R[]C[]")]
    [TestCase(241, "-", "x!R[-1048575]C[]")]
    [TestCase(248, "-", "x!R[]C[]")]
    [Issue("399")]
    public void Address_counts_a_bracket_as_one_character(int length, string sign, string end)
    {
        using var wb = new XLWorkbook();
        var result = wb.AddWorksheet().Cell("A1");
        result.FormulaA1 = $"ADDRESS({sign}1048575,{sign}16383,4,FALSE,REPT(\"x\",{length}))";
        Assert.That(result.GetText(), Does.EndWith(end));
    }

    [TestCase("\u00A4x", false)]
    [TestCase("\u20ACx", true)]
    [TestCase("\U0001F600", false)]
    [TestCase("x\U0001F600", false)]
    public void Indirect_reads_the_sheet_name_that_address_writes(string name, bool hasApostrophes)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet(name);
        ws.Cell("A1").Value = 7;

        Assert.AreEqual(hasApostrophes ? $"'{name}'!$A$1" : $"{name}!$A$1", ws.Evaluate($"ADDRESS(1,1,1,TRUE,\"{name}\")"));
        Assert.AreEqual(7, ws.Evaluate($"INDIRECT(ADDRESS(1,1,1,TRUE,\"{name}\"))"));
    }

    [TestCase("[Book1.xlsx]Sheet1!A1", 1)]
    [TestCase("[BOOK1.XLSX]sheet1!$A$1", 1)]
    [TestCase("'[Book1.xlsx]My sheet'!A1", 2)]
    [TestCase("'[Bob''s.xlsx]Sheet1'!A1", 1, "Bob's.xlsx")]
    [TestCase("'[Bobs.xlsx]Sheet1'!A1", XLError.CellReference, "Bob's.xlsx")]
    [TestCase("[Book2.xlsx]Sheet1!A1", XLError.CellReference)]
    [TestCase("[Book1.xlsx]A1", XLError.CellReference)]
    public void Indirect_accepts_the_name_of_the_own_workbook(string text, object expected, string fileName = "Book1.xlsx")
    {
        var folder = Directory.CreateTempSubdirectory();
        var path = Path.Combine(folder.FullName, fileName);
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

    [Test]
    public void Indirect_with_a_file_name_changes_after_a_save_to_a_new_file()
    {
        var folder = Directory.CreateTempSubdirectory();
        try
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet("Sheet1");
            ws.Cell("A1").Value = 1;
            ws.Cell("B1").FormulaA1 = "INDIRECT(\"[Book1.xlsx]Sheet1!A1\")";
            ws.Cell("B2").FormulaA1 = "SUM(A1:A2)";
            Assert.AreEqual((XLCellValue)XLError.CellReference, ws.Cell("B1").Value);
            Assert.AreEqual((XLCellValue)1, ws.Cell("B2").Value);

            wb.SaveAs(Path.Combine(folder.FullName, "Book1.xlsx"));
            Assert.IsFalse(ws.Cell("B2").NeedsRecalculation);
            Assert.AreEqual((XLCellValue)1, ws.Cell("B1").Value);

            wb.SaveAs(Path.Combine(folder.FullName, "Book2.xlsx"));
            Assert.AreEqual((XLCellValue)XLError.CellReference, ws.Cell("B1").Value);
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
