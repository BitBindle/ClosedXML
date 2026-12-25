using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.RichText;

/// <summary>
/// Tests of the rich text of cells that get their value from a formula.
/// </summary>
[TestFixture]
internal class RichTextOfFormulaTests
{
    private static readonly Dictionary<string, Action<IXLRichText>> Changes = new()
    {
        { "AddText", r => r.AddText("bold").SetBold() },
        { "AddText with font", r => r.AddText("bold", new XLWorkbook().Style.Font) },
        { "AddNewLine", r => r.AddNewLine() },
        { "ClearText", r => r.ClearText() },
        { "ClearText and AddText", r => r.ClearText().AddText("bold").SetBold() },
        { "ClearFont", r => r.ClearFont() },
        { "Substring with format", r => r.Substring(1, 1).SetBold() },
        { "Substring with size", r => r.Substring(1).FontSize = 20 },
        { "SetItalic", r => r.SetItalic() },
        { "FontName", r => r.FontName = "Arial" },
        { "Text of a string", r => ((XLRichText)r).First<IXLRichString>().Text = "new" },
        { "Format of a string", r => r.First().FontColor = XLColor.Red },
        { "AddText of a string", r => r.First().AddText("more") },
        { "CopyFrom", r =>
            {
                using var wb = new XLWorkbook();
                var source = wb.AddWorksheet().Cell("A1").SetValue("source").CreateRichText();
                source.AddText("bold").SetBold();
                r.CopyFrom(source);
            }
        },
        { "Phonetics add", r => r.Phonetics.Add("ph", 0, 1) },
        { "Phonetics format", r => r.Phonetics.SetFontSize(8) },
        { "Phonetics type", r => r.Phonetics.Type = XLPhoneticType.Hiragana },
        { "Phonetics alignment", r => r.Phonetics.Alignment = XLPhoneticAlignment.Center },
    };

    private static IEnumerable<string> ChangeNames => Changes.Keys;

    [Test]
    [Issue("246")]
    public void Change_of_rich_text_replaces_the_formula([ValueSource(nameof(ChangeNames))] string change, [Values] bool create)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").FormulaA1 = "6*7*10";
        ws.Cell("A2").Value = "420";
        ws.Cell("B1").FormulaA1 = "A1&\"\"";
        Assert.AreEqual("420", ws.Cell("B1").Value);

        Changes[change](create ? ws.Cell("A1").CreateRichText() : ws.Cell("A1").GetRichText());
        Changes[change](ws.Cell("A2").CreateRichText());

        // The text cell shows the content that the change must give.
        Assert.IsTrue(ws.Cell("A1").HasRichText);
        AssertContent();
        wb.RecalculateAllFormulas();
        AssertContent();
        Assert.AreEqual(ws.Cell("A2").GetText(), ws.Cell("B1").Value);

        using var stream = new MemoryStream();
        wb.SaveAs(stream);
        using var loaded = new XLWorkbook(stream);
        ws = loaded.Worksheet(1);
        loaded.RecalculateAllFormulas();
        AssertContent();

        void AssertContent()
        {
            var cell = (XLCell)ws.Cell("A1");
            Assert.IsFalse(cell.HasFormula);
            Assert.IsTrue(cell.ShareString);
            Assert.AreEqual(ws.Cell("A2").HasRichText, cell.HasRichText);
            Assert.AreEqual(((XLCell)ws.Cell("A2")).RichText, cell.RichText);
            Assert.AreEqual(ws.Cell("A2").Value, cell.Value);
        }
    }

    [TestCase("1+1", "2")]
    [TestCase("\"text\"", "text")]
    [TestCase("\"\"", "")]
    [TestCase("1/0", "#DIV/0!")]
    [Issue("246")]
    public void Read_of_rich_text_does_not_change_the_cell(string formula, string expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var cell = (XLCell)ws.Cell("A2");
        cell.FormulaA1 = formula;

        // The first read calculates the formula.
        var richText = cell.GetRichText();

        Assert.AreEqual(expected, richText.Text);
        Assert.AreEqual(expected.Length > 0 ? 1 : 0, richText.Count);
        var value = cell.Value;
        for (var i = 0; i < 2; ++i)
        {
            _ = cell.GetRichText().ToString();
            _ = cell.GetRichText().Phonetics.Count;
            _ = cell.GetRichText().HasPhonetics;
            if (expected.Length > 0)
                Assert.AreEqual(expected[..1], cell.GetRichText().Substring(0, 1).Text);

            Assert.IsFalse(cell.HasRichText);
            Assert.AreEqual(formula, cell.FormulaA1);
            Assert.AreEqual(value, cell.Value);
            wb.RecalculateAllFormulas();
        }

        using var stream = new MemoryStream();
        wb.SaveAs(stream);
        using var loaded = new XLWorkbook(stream);
        Assert.AreEqual(formula, loaded.Worksheet(1).Cell("A2").FormulaA1);
        Assert.AreEqual(value, loaded.Worksheet(1).Cell("A2").Value);
        Assert.IsFalse(loaded.Worksheet(1).Cell("A2").HasRichText);
    }

    [Test]
    [Issue("246")]
    public void Read_of_rich_text_uses_the_last_value_if_the_calculation_fails()
    {
        using var wb = new XLWorkbook();
        var cell = wb.AddWorksheet().Cell("A1");
        cell.Value = "last";
        cell.FormulaA1 = "A1&\"!\"";
        Assert.Throws<InvalidOperationException>(() => _ = cell.Value);

        var richText = cell.GetRichText();

        Assert.AreEqual("last", richText.Text);
        Assert.IsTrue(cell.HasFormula);
        richText.SetBold();
        Assert.IsFalse(cell.HasFormula);
        Assert.AreEqual("last", cell.Value);
    }

    [TestCase("30")]
    [TestCase("'30")]
    [Issue("246")]
    public void Rich_text_of_a_totals_cell_replaces_the_function(string text)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var table = ws.Cell("A1").InsertTable(new[] { new { a = 1, b = 10 }, new { a = 2, b = 20 } }, "Data");
        table.ShowTotalsRow = true;
        table.Field("a").TotalsRowLabel = "Total";
        table.Field("b").TotalsRowFunction = XLTotalsRowFunction.Sum;
        var cell = ws.Cell("B4");

        Assert.AreEqual("30", cell.GetRichText().Text);
        Assert.AreEqual(XLTotalsRowFunction.Sum, table.Field("b").TotalsRowFunction);

        var richText = cell.GetRichText();
        richText.ClearText().AddText(text).SetBold();
        richText.AddText(" sum");

        AssertTotals(ws);
        using var stream = new MemoryStream();
        wb.SaveAs(stream);
        using var loaded = new XLWorkbook(stream);
        loaded.RecalculateAllFormulas();
        AssertTotals(loaded.Worksheet(1));

        void AssertTotals(IXLWorksheet sheet)
        {
            var fields = sheet.Table("Data");
            Assert.AreEqual(XLTotalsRowFunction.None, fields.Field("b").TotalsRowFunction);
            Assert.AreEqual("Total", fields.Field("a").TotalsRowLabel);
            Assert.IsFalse(sheet.Cell("B4").HasFormula);
            Assert.AreEqual(text + " sum", sheet.Cell("B4").Value);
            Assert.IsTrue(sheet.Cell("B4").GetRichText().First().Bold);
        }
    }

    private static readonly Dictionary<string, Action<IXLRichText>> LongTexts = new()
    {
        { "AddText", r => r.AddText(new string('b', 20000)) },
        { "AddText with font", r => r.AddText(new string('b', 20000), new XLWorkbook().Style.Font) },
        { "AddText of a string", r => r.First().AddText(new string('b', 20000)) },
        { "Text of a string", r => r.First().Text = new string('b', 32768) },
        { "CopyFrom", r =>
            {
                // The constructor does not write the text to the cell, so it does not check the limit.
                using var wb = new XLWorkbook();
                var source = new XLRichText((XLCell)wb.AddWorksheet().Cell("A1"), ((XLCell)wb.Worksheet(1).Cell("A1")).GetFormat().Font, new string('b', 32768));
                r.CopyFrom(source);
            }
        },
    };

    private static IEnumerable<string> LongTextNames => LongTexts.Keys;

    [Test]
    [Issue("246")]
    public void Too_long_text_does_not_change_the_cell([ValueSource(nameof(LongTextNames))] string change, [Values("formula", "spill", "totals", "header", "rich text")] string kind)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var text = new string('a', 20000);
        const string formula = "REPT(\"a\",20000)";
        var cell = (XLCell)ws.Cell("B1");
        IXLTable table = null;
        switch (kind)
        {
            case "formula":
                cell.FormulaA1 = formula;
                break;
            case "spill":
                ws.Cell("A1").SetDynamicFormulaA1("REPT(\"a\",{1,20000})");
                break;
            case "rich text":
                cell.CreateRichText().AddText(text).SetBold();
                break;
            default:
                table = ws.Cell("B1").InsertTable(new[] { new { a = 1 } }, "Data");
                table.ShowTotalsRow = true;
                cell = (XLCell)ws.Cell(kind == "header" ? "B1" : "B3");
                if (kind == "header")
                    cell.FormulaA1 = formula;
                else
                    table.Field(0).TotalsRowFormulaA1 = formula;
                break;
        }

        wb.RecalculateAllFormulas();
        var oldFormula = cell.GetValueFormula();
        var oldRichText = cell.RichText;
        var richText = cell.GetRichText();

        Assert.Throws<ArgumentOutOfRangeException>(() => LongTexts[change](richText));

        // The object also keeps its text, so the next change can be correct.
        Assert.AreEqual(text, richText.Text);
        Assert.AreEqual(text.Length, richText.Length);
        Assert.AreEqual(1, richText.Count);
        Assert.AreSame(oldFormula, cell.GetValueFormula());
        Assert.AreEqual(kind != "rich text", oldFormula is not null);
        Assert.AreEqual(oldRichText, cell.RichText);
        wb.RecalculateAllFormulas();
        Assert.AreEqual(text, cell.Value);
        if (kind == "totals")
            Assert.AreEqual(XLTotalsRowFunction.Custom, table.Field(0).TotalsRowFunction);

        using var stream = new MemoryStream();
        Assert.DoesNotThrow(() => wb.SaveAs(stream));

        richText.AddText("bold").SetBold();
        Assert.AreEqual(text + "bold", cell.Value);
        Assert.IsTrue(cell.HasRichText);
        Assert.IsNull(cell.GetValueFormula());
    }

    [Test]
    [Issue("246")]
    public void Longest_text_of_a_cell_can_replace_the_formula()
    {
        using var wb = new XLWorkbook();
        var cell = wb.AddWorksheet().Cell("A1");
        cell.FormulaA1 = "REPT(\"a\",20000)";

        cell.GetRichText().AddText(new string('b', 12767)).SetBold();

        Assert.AreEqual(32767, cell.GetText().Length);
        Assert.IsFalse(cell.HasFormula);
    }

    [Test]
    public void Text_of_a_comment_must_not_be_null()
    {
        using var wb = new XLWorkbook();
        var comment = wb.AddWorksheet().Cell("A1").CreateComment();
        comment.AddText("text");

        Assert.Throws<ArgumentNullException>(() => comment.AddText(null));
        Assert.Throws<ArgumentNullException>(() => comment.AddText(null, wb.Style.Font));
        Assert.Throws<ArgumentNullException>(() => comment.First().Text = null);

        Assert.AreEqual("text", comment.Text);
        Assert.AreEqual(1, comment.Count);
        using var stream = new MemoryStream();
        Assert.DoesNotThrow(() => wb.SaveAs(stream));
    }

    [Test]
    [Issue("246")]
    public void Refused_change_keeps_the_object([ValueSource(nameof(ChangeNames))] string change)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Range("A1:A2").FormulaArrayA1 = "\"te\"&\"xt\"";
        ws.Cell("B1").FormulaA1 = "A1";
        var richText = ws.Cell("A1").GetRichText();
        var expected = ws.Cell("B1").GetRichText();

        Assert.Throws<InvalidOperationException>(() => Changes[change](richText));

        // Substring alone is not a change, but it splits the strings.
        if (change.StartsWith("Substring"))
            _ = change == "Substring with size" ? expected.Substring(1) : expected.Substring(1, 1);

        // The comparison includes the text, the formats and the phonetics.
        Assert.AreEqual("text", richText.Text);
        _ = expected.Phonetics;
        _ = richText.Phonetics;
        Assert.IsTrue(richText.Equals(expected));
        Assert.IsTrue(ws.Cell("A1").HasArrayFormula);
    }

    [Test]
    public void Refused_change_of_phonetics_keeps_the_object()
    {
        using var wb = new XLWorkbook();
        var cell = wb.AddWorksheet().Cell("A1").SetValue("text");
        var richText = cell.CreateRichText();
        richText.SetBold();
        richText.Phonetics.Add("ph", 0, 2);

        // A phonetic run must be in the text.
        Assert.Catch(() => richText.Phonetics.Add("ph", 3, 9));
        Assert.Catch(() => richText.ClearText());

        Assert.AreEqual(1, richText.Phonetics.Count);
        Assert.AreEqual("text", richText.Text);
        richText.AddText("more");
        Assert.AreEqual("textmore", cell.Value);

        cell.Value = "new";
        Assert.Throws<InvalidOperationException>(() => richText.Phonetics.ClearText());
        Assert.Throws<InvalidOperationException>(() => richText.Phonetics.ClearFont());
        Assert.AreEqual(1, richText.Phonetics.Count);
    }

    [Test]
    [Issue("246")]
    public void Label_of_spaces_changes_with_the_text_of_the_cell()
    {
        using var wb = new XLWorkbook();
        var table = wb.AddWorksheet().Cell("A1").InsertTable(new[] { new { a = 1 } }, "Data");
        table.ShowTotalsRow = true;
        table.Field("a").TotalsRowLabel = "  ";
        var richText = table.Field("a").TotalsCell.GetRichText();

        richText.First().SetBold();
        Assert.AreEqual("  ", table.Field("a").TotalsRowLabel);

        richText.ClearText();
        Assert.AreEqual(string.Empty, table.Field("a").TotalsRowLabel);
    }

    [TestCase("'30", "30")]
    [TestCase("total", "total")]
    [TestCase(null, "")]
    [Issue("246")]
    public void Read_of_a_totals_cell_keeps_the_label(string label, string text)
    {
        using var wb = new XLWorkbook();
        var table = wb.AddWorksheet().Cell("A1").InsertTable(new[] { new { a = 1 } }, "Data");
        table.ShowTotalsRow = true;
        if (label is not null)
            table.Field("a").TotalsRowLabel = label;

        Assert.AreEqual(text, table.Field("a").TotalsCell.GetRichText().Text);
        Assert.AreEqual(label, table.Field("a").TotalsRowLabel);

        table.Field("a").TotalsCell.GetRichText().AddText("!");
        Assert.AreEqual(text + "!", table.Field("a").TotalsRowLabel);
    }

    [Test]
    public void Length_changes_with_the_text_of_a_string()
    {
        using var wb = new XLWorkbook();
        var richText = wb.AddWorksheet().Cell("A1").SetValue("a").CreateRichText();

        richText.First().Text = "abc";

        Assert.AreEqual(3, richText.Length);
        Assert.AreEqual("bc", richText.Substring(1).Text);
    }

    [Test]
    [Issue("246")]
    public void Totals_cell_is_a_label_also_with_equal_header_texts()
    {
        using var wb = new XLWorkbook();
        var ws = (XLWorksheet)wb.AddWorksheet();
        var table = ws.Cell("A1").InsertTable(new[] { new { a = 1, b = 10 } }, "Data");
        table.ShowTotalsRow = true;
        table.Field("b").TotalsRowFunction = XLTotalsRowFunction.Sum;

        // The move of the table makes the names of its fields out of date. With equal texts, the table can't read them again.
        ws.Row(1).InsertRowsAbove(1);
        ws.Internals.CellsCollection.ValueSlice.SetCellValue(new Point(2, 2), "a");

        ws.Cell("B4").CreateRichText().ClearText().AddText("bold").SetBold();

        ws.Cell("B2").Value = "b";
        Assert.AreEqual(XLTotalsRowFunction.None, table.Field("b").TotalsRowFunction);
        Assert.AreEqual("bold", table.Field("b").TotalsRowLabel);
    }

    [Test]
    [Issue("246")]
    public void Rich_text_of_a_header_cell_replaces_the_formula([Values] bool create)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertTable(new[] { new { a = 1, b = 10 } }, "Data");
        ws.Cell("A1").FormulaA1 = "\"a\"&\"\"";

        ChangeText(ws.Cell("A1"), create);

        Assert.IsFalse(ws.Cell("A1").HasFormula);
        Assert.AreEqual("abold", ws.Cell("A1").Value);
        Assert.IsTrue(ws.Cell("A1").HasRichText);
    }

    [Test]
    [Issue("246")]
    public void Changes_after_the_first_change_go_to_the_cell()
    {
        using var wb = new XLWorkbook();
        var cell = wb.AddWorksheet().Cell("A1");
        cell.FormulaA1 = "1+1";
        var richText = cell.GetRichText();

        var part = richText.Substring(0, 1);
        richText.AddText("a");
        richText.AddText("b").SetItalic();
        richText.Substring(1, 1).SetBold();
        part.SetUnderline();

        Assert.AreEqual("2ab", cell.GetText());
        Assert.AreEqual(((XLRichText)richText).Select<IXLRichString, bool>(s => s.Bold), cell.GetRichText().Select(s => s.Bold));
        Assert.AreEqual(XLFontUnderlineValues.Single, cell.GetRichText().First().Underline);
    }

    [Test]
    public void Substring_does_not_add_empty_strings()
    {
        using var wb = new XLWorkbook();
        var richText = wb.AddWorksheet().Cell("A1").SetValue("text").CreateRichText();

        for (var i = 0; i < 3; ++i)
            Assert.AreEqual("te", richText.Substring(0, 2).Text);

        Assert.AreEqual("te|xt", string.Join("|", richText.Select(s => s.Text)));
        Assert.AreEqual("e|x", string.Join("|", richText.Substring(1, 2).Select(s => s.Text)));
    }

    [Test]
    [Issue("246")]
    [Issue("273")]
    public void Change_of_a_split_string_changes_its_characters([Values] bool isFormula, [Values] bool isSubstring)
    {
        using var wb = new XLWorkbook();
        var cell = CreateTextCell(wb, isFormula);
        var richText = cell.GetRichText();
        var old = isSubstring ? richText.Substring(0, 3).First() : richText.First();
        Assert.AreEqual("t", richText.Substring(0, 1).Text);

        // The new text has no clear place in the strings that replaced the old string.
        Assert.Throws<InvalidOperationException>(() => old.Text = "new");
        Assert.AreEqual(isFormula, cell.HasFormula);
        Assert.AreEqual("text", cell.Value);

        old.SetBold();

        Assert.IsFalse(cell.HasFormula);
        Assert.AreEqual("text", cell.Value);
        Assert.AreEqual("text", richText.Text);
        Assert.AreEqual(
            isSubstring ? "t:True|ex:True|t:False" : "t:True|ext:True",
            string.Join("|", cell.GetRichText().Select(s => $"{s.Text}:{s.Bold}")));
    }

    [Test]
    [Issue("246")]
    public void Substring_keeps_a_string_that_it_does_not_split([Values] bool isFormula)
    {
        using var wb = new XLWorkbook();
        var cell = CreateTextCell(wb, isFormula);
        var richText = cell.GetRichText();
        var first = richText.First();
        Assert.AreEqual("text", richText.Substring(0).Text);
        Assert.AreSame(first, richText.First());

        var part = richText.Substring(1, 2);
        _ = richText.Substring(0, 3);
        _ = richText.Substring(1);
        part.SetBold();

        Assert.IsFalse(cell.HasFormula);
        Assert.AreEqual("text", cell.Value);
        Assert.AreEqual("t:False|ex:True|t:False", string.Join("|", cell.GetRichText().Select(s => $"{s.Text}:{s.Bold}")));
    }

    [TestCase("ClearText")]
    [TestCase("CopyFrom")]
    [Issue("246")]
    [Issue("273")]
    public void Change_of_a_removed_string_does_not_change_the_cell(string change)
    {
        using var wb = new XLWorkbook();
        var cell = CreateTextCell(wb, isFormula: true);
        var richText = cell.GetRichText();
        var old = richText.First();
        var part = richText.Substring(0, 2);
        Changes[change](richText);
        var content = ((XLCell)cell).RichText;

        Assert.Throws<InvalidOperationException>(() => old.SetBold());
        Assert.Throws<InvalidOperationException>(() => old.Text = "new");
        Assert.Throws<InvalidOperationException>(() => part.SetBold());
        Assert.Throws<InvalidOperationException>(() => part.First().Text = "new");

        Assert.AreSame(content, ((XLCell)cell).RichText);
        Assert.AreEqual("text", old.Text);
        Assert.IsFalse(old.Bold);
    }

    [Test]
    public void Substring_of_an_old_object_is_only_a_read()
    {
        using var wb = new XLWorkbook();
        var cell = CreateTextCell(wb, isFormula: false);
        var richText = cell.CreateRichText();
        cell.Value = "new";

        var part = richText.Substring(0, 1);

        Assert.AreEqual("t", part.Text);
        Assert.Throws<InvalidOperationException>(() => part.SetBold());
        Assert.IsFalse(part.First().Bold);
        Assert.AreEqual("text", richText.Text);
        Assert.AreEqual("new", cell.Value);
    }

    private static readonly Dictionary<string, Action<IXLRichText>> SameContents = new()
    {
        { "Substring", r => Assert.AreEqual("te", r.Substring(0, 2).Text) },
        { "Substring from index", r => Assert.AreEqual("ext", r.Substring(1).Text) },
        { "Text", r => Assert.AreEqual("text", r.Text) },
        { "ToString", r => Assert.AreEqual("text", r.ToString()) },
        { "Length", r => Assert.AreEqual(4, r.Length) },
        { "Count", r => Assert.AreEqual(1, r.Count) },
        { "Enumeration", r => Assert.AreEqual("text", string.Concat(r.Select(s => s.Text))) },
        { "HasPhonetics", r => Assert.IsFalse(r.HasPhonetics) },
        { "Phonetics", r => Assert.AreEqual(0, r.Phonetics.Count) },
        { "Font of a string", r => Assert.IsFalse(r.First().Bold || r.First().Italic || r.First().FontSize < 1 || r.First().FontName.Length == 0) },
        { "Font of the phonetics", r => Assert.IsFalse(r.Phonetics.Bold || r.Phonetics.FontSize < 1) },
        { "Equals", r => Assert.IsTrue(r.Equals(r)) },
        { "Same format", r => r.SetBold(false) },
        { "Same format of a string", r => r.First().FontSize = r.First().FontSize },
        { "Same format of a part", r => r.Substring(1, 2).SetBold(false) },
        { "Same text of a string", r => r.First().Text = "text" },
        { "Same type of the phonetics", r => r.Phonetics.Type = r.Phonetics.Type },
        { "Same format of the phonetics", r => r.Phonetics.SetBold(false) },
        { "Phonetics and same format", r => r.SetBold(r.Phonetics.Bold) },
        { "ClearFont", r => r.ClearFont() },
        { "Empty text", r => r.AddText(string.Empty).SetBold() },
    };

    private static IEnumerable<string> SameContentNames => SameContents.Keys;

    [Test]
    [Issue("246")]
    public void Same_content_does_not_make_a_different_object_old(
        [ValueSource(nameof(SameContentNames))] string action, [Values("text", "formula", "changed formula")] string kind)
    {
        using var wb = new XLWorkbook();
        var cell = CreateTextCell(wb, isFormula: kind != "text");
        var first = cell.GetRichText();
        if (kind == "changed formula")
            first.ClearText().AddText("text");

        var second = cell.GetRichText();

        SameContents[action](first);
        SameContents[action](second);
        SameContents[action](first);
        second.AddText("x").SetItalic();

        Assert.AreEqual("textx", cell.Value);
        Assert.IsTrue(cell.GetRichText().Last().Italic);
        Assert.Throws<InvalidOperationException>(() => first.AddText("y"));
        Assert.AreEqual("textx", cell.Value);
    }

    [TestCase("Format of a part")]
    [TestCase("Format at a different position")]
    [TestCase("Phonetics type")]
    [TestCase("Phonetics alignment")]
    [TestCase("Phonetics format")]
    [TestCase("Phonetics add")]
    [Issue("246")]
    public void Different_content_with_the_same_text_makes_an_object_old(string change)
    {
        using var wb = new XLWorkbook();
        var cell = CreateTextCell(wb, isFormula: false);
        cell.GetRichText().Substring(0, 2).SetBold();
        var first = cell.GetRichText();
        var second = cell.GetRichText();
        _ = second.Substring(1);
        if (change == "Format of a part")
            first.Substring(3).SetBold();
        else if (change == "Format at a different position")
            first.Substring(2, 1).SetBold();
        else
            Changes[change](first);

        var content = ((XLCell)cell).RichText;
        Assert.Throws<InvalidOperationException>(() => second.AddText("x"));

        Assert.AreEqual(content, ((XLCell)cell).RichText);
    }

    [TestCase("rich text")]
    [TestCase("value")]
    [TestCase("formula")]
    [TestCase("new rich text")]
    [Issue("246")]
    public void Old_object_does_not_write_over_new_content(string content)
    {
        using var wb = new XLWorkbook();
        var cell = wb.AddWorksheet().Cell("A1");
        cell.FormulaA1 = "1+1";
        var first = cell.GetRichText();
        var second = cell.GetRichText();
        switch (content)
        {
            case "rich text":
                first.AddText("first").SetBold();
                break;
            case "value":
                cell.Value = "2first";
                break;
            case "formula":
                cell.FormulaA1 = "\"2first\"";
                break;
            case "new rich text":
                cell.CreateRichText().AddText("first");
                break;
        }

        Assert.Throws<InvalidOperationException>(() => second.AddText("second"));
        Assert.Throws<InvalidOperationException>(() => second.SetBold());

        Assert.AreEqual("2first", cell.Value);
        Assert.AreEqual(content == "formula", cell.HasFormula);
        if (content == "rich text")
        {
            Assert.IsTrue(cell.GetRichText().Last().Bold);
            first.AddText("!");
            Assert.AreEqual("2first!", cell.Value);
        }
    }

    [Test]
    [Issue("246")]
    public void Object_of_a_rich_text_does_not_write_to_a_cell_with_a_new_formula([Values] bool calculate)
    {
        using var wb = new XLWorkbook();
        var cell = wb.AddWorksheet().Cell("A1");
        var richText = cell.CreateRichText();
        richText.AddText("text");
        cell.FormulaA1 = "\"a\"&\"b\"";
        if (calculate)
            wb.RecalculateAllFormulas();

        Assert.IsFalse(cell.HasRichText);
        Assert.AreEqual("ab", cell.GetRichText().Text);
        Assert.Throws<InvalidOperationException>(() => richText.AddText("more"));
        Assert.AreEqual("ab", cell.Value);
        Assert.IsTrue(cell.HasFormula);
    }

    [Test]
    [Issue("246")]
    public void Array_formula_of_one_cell_becomes_rich_text([Values] bool create)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Range("A1:A1").FormulaArrayA1 = "1+1";

        ChangeText(ws.Cell("A1"), create);

        Assert.IsFalse(ws.Cell("A1").HasArrayFormula);
        Assert.AreEqual("2bold", ws.Cell("A1").Value);
    }

    [TestCase("array", "A2")]
    [TestCase("array", "A1")]
    [TestCase("data table", "B2")]
    [Issue("246")]
    public void Part_of_an_array_formula_keeps_its_content(string kind, string address)
    {
        using var wb = new XLWorkbook();
        var ws = (XLWorksheet)wb.AddWorksheet();
        if (kind == "array")
        {
            ws.Range("A1:B3").FormulaArrayA1 = "1+1";
        }
        else
        {
            var area = Area.Parse("A1:B3");
            foreach (var point in area)
                ws.Cell(point.Row, point.Column).Value = 2;

            ws.Cell("A1").Formula = XLCellFormula.DataTable1D(area, new Point(9, 9), false, true);
        }

        var cell = ws.Cell(address);
        var richText = cell.GetRichText();
        Assert.AreEqual("2", richText.Text);
        Assert.Throws<InvalidOperationException>(() => cell.CreateRichText());
        Assert.Throws<InvalidOperationException>(() => richText.AddText("bold"));

        Assert.AreEqual(2, cell.CachedValue);
        Assert.IsFalse(cell.HasRichText);
        Assert.IsNotNull(ws.Cell("A1").Formula);
    }

    [Test]
    [Issue("246")]
    public void Read_of_a_spill_cell_keeps_the_spill([Values("C1", "C2")] string address, [Values] bool isCalculated)
    {
        using var wb = new XLWorkbook();
        var ws = CreateSpill(wb);
        if (isCalculated)
            wb.RecalculateAllFormulas();

        var expected = address == "C1" ? "1" : "2";
        var richText = ws.Cell(address).GetRichText();

        Assert.AreEqual(expected, richText.Text);
        wb.RecalculateAllFormulas();
        Assert.AreEqual("1,2,3", string.Join(",", ws.Cells("C1:C3").Select(cell => cell.Value)));

        richText.AddText("bold").SetBold();

        Assert.AreEqual(expected + "bold", ws.Cell(address).Value);
        Assert.IsTrue(ws.Cell(address).HasRichText);
        Assert.AreEqual(address == "C1" ? "1bold" : "#SPILL!", ws.Cell("C1").Value.ToString());
        Assert.AreEqual(address == "C2", ws.Cell("C1").HasFormula);
        Assert.IsTrue(ws.Cell("C3").Value.IsBlank);
    }

    [Test]
    [Issue("246")]
    public void Object_of_a_removed_spill_does_not_write()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSpill(wb);
        var richText = ws.Cell("C3").GetRichText();
        ws.Range("A1:A3").Clear();
        ws.Cell("C1").SetDynamicFormulaA1("A1:A2");
        ws.Cell("C3").Value = "new";

        Assert.Throws<InvalidOperationException>(() => richText.AddText("bold"));

        Assert.AreEqual("new", ws.Cell("C3").Value);
    }

    private static readonly Dictionary<string, Action<IXLWorksheet>> Shifts = new()
    {
        { "insert row", ws => ws.Row(1).InsertRowsAbove(1) },
        { "delete row", ws => ws.Row(1).Delete() },
        { "insert column", ws => ws.Column(1).InsertColumnsBefore(1) },
        { "delete column", ws => ws.Column(1).Delete() },
        { "insert cells", ws => ws.Range("B2:E2").InsertRowsAbove(1) },
        { "delete cells", ws => ws.Range("B2:B5").Delete(XLShiftDeletedCells.ShiftCellsLeft) },
    };

    private static IEnumerable<string> ShiftNames => Shifts.Keys;

    [Test]
    [Issue("246")]
    public void Object_does_not_write_after_the_formula_moved(
        [ValueSource(nameof(ShiftNames))] string shift, [Values("normal", "array", "spill")] string kind, [Values] bool calculate)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        if (kind == "normal")
            ws.Cell("C3").FormulaA1 = "1+1";
        else if (kind == "array")
            ws.Range("C3:C3").FormulaArrayA1 = "1+1";
        else
            ws.Cell("C3").SetDynamicFormulaA1("SEQUENCE(2,2)");

        wb.RecalculateAllFormulas();
        var objects = ws.CellsUsed().Select(cell => cell.GetRichText()).ToList();
        Assert.AreEqual(kind == "spill" ? 4 : 1, objects.Count);
        Shifts[shift](ws);
        if (calculate)
            wb.RecalculateAllFormulas();

        foreach (var richText in objects)
        {
            // The formula can now spill to the cell of the object, or it can be in this cell.
            var text = richText.Text;
            Assert.Throws<InvalidOperationException>(() => richText.AddText("bold"));
            Assert.AreEqual(text, richText.Text);
        }

        wb.RecalculateAllFormulas();
        Assert.AreEqual(kind == "spill" ? "1,2,3,4" : "2", string.Join(",", ws.CellsUsed().Select(cell => cell.Value)));
        Assert.AreEqual(1, ws.CellsUsed(cell => cell.HasFormula).Count());
    }

    [Test]
    [Issue("246")]
    public void Object_writes_after_a_shift_that_does_not_move_the_formula([Values] bool isSpill)
    {
        using var wb = new XLWorkbook();
        var ws = CreateSpill(wb);
        var cell = ws.Cell(isSpill ? "C2" : "C1");
        var richText = cell.GetRichText();
        ws.Row(9).InsertRowsAbove(1);
        ws.Column(4).Delete();
        wb.RecalculateAllFormulas();

        richText.AddText("bold");

        Assert.AreEqual(isSpill ? "2bold" : "1bold", cell.Value);
    }

    [Test]
    [Issue("246")]
    public void Object_does_not_write_over_an_equal_formula([Values] bool isSort)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").FormulaA1 = "2+1";
        ws.Cell("A2").FormulaA1 = "1+1";
        ws.Cell("B1").FormulaA1 = "2+1";
        var richText = ws.Cell("A1").GetRichText();
        if (isSort)
            ws.Range("A1:A2").Sort();
        else
            ws.Cell("B1").CopyTo("A1");

        Assert.Throws<InvalidOperationException>(() => richText.AddText("bold"));

        Assert.AreEqual(isSort ? "1+1" : "2+1", ws.Cell("A1").FormulaA1);
    }

    [Test]
    [Issue("246")]
    public void Object_keeps_the_old_text_after_a_new_result()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = 1;
        ws.Cell("B1").FormulaA1 = "A1+1";
        var richText = ws.Cell("B1").GetRichText();
        ws.Cell("A1").Value = 5;
        Assert.AreEqual(6, ws.Cell("B1").Value);

        richText.AddText("bold");

        Assert.AreEqual("2bold", ws.Cell("B1").Value);
        Assert.IsFalse(ws.Cell("B1").HasFormula);
    }

    [Test]
    [Issue("246")]
    public void Rich_text_in_a_calculated_cell_of_a_file_is_not_a_rich_text([Values] bool isSpill)
    {
        using var wb = new XLWorkbook();
        var ws = (XLWorksheet)wb.AddWorksheet();
        ws.Cell("D1").CreateRichText().AddText("rich").SetBold();
        if (isSpill)
        {
            ws.Cell("A1").SetDynamicFormulaA1("SEQUENCE(1,2)");
            wb.RecalculateAllFormulas();
        }
        else
        {
            ws.Cell("A1").Formula = XLCellFormula.DataTable1D(Area.Parse("A1:B1"), new Point(9, 9), false, true);
        }

        // Only a file can have such a cell.
        var cell = ws.Cell("B1");
        ws.Internals.CellsCollection.ValueSlice.SetRichText(cell.Point, ws.Cell("D1").RichText);

        Assert.IsFalse(cell.HasRichText);
        var richText = cell.GetRichText();
        Assert.AreEqual("rich", richText.Text);
        if (isSpill)
        {
            richText.AddText("bold");
            Assert.AreEqual("richbold", cell.Value);
            Assert.AreEqual(XLError.Spill, ws.Cell("A1").Value);
        }
        else
        {
            Assert.Throws<InvalidOperationException>(() => richText.AddText("bold"));
            Assert.AreEqual("rich", cell.CachedValue);
        }
    }

    [Test]
    [Issue("246")]
    public void Totals_cell_with_an_inline_text_keeps_its_content([Values("value", "GetRichText", "CreateRichText")] string kind)
    {
        using var wb = new XLWorkbook();
        var table = wb.AddWorksheet().Cell("A1").InsertTable(new[] { new { a = 1 } }, "Data");
        table.ShowTotalsRow = true;
        var cell = (XLCell)table.Field("a").TotalsCell;
        cell.ShareString = false;
        if (kind == "value")
            cell.Value = "Total";
        else
            (kind == "GetRichText" ? cell.GetRichText() : cell.CreateRichText()).AddText("Total").SetBold();

        cell.ShareString = false;
        var content = cell.RichText;

        // The second save uses the content of a loaded inline text.
        var workbook = wb;
        for (var i = 0; i < 2; ++i)
        {
            var stream = new MemoryStream();
            workbook.SaveAs(stream);
            workbook = new XLWorkbook(stream);
            cell = (XLCell)workbook.Worksheet(1).Cell("A3");
            Assert.AreEqual("Total", cell.Value);
            Assert.AreEqual(content, cell.RichText);
            Assert.AreEqual("Total", workbook.Worksheet(1).Table("Data").Field("a").TotalsRowLabel);

            // Excel needs the label in the shared strings.
            Assert.IsTrue(cell.ShareString);
            var totalsCell = PackageEditor.Read(stream, "xl/worksheets/sheet1.xml").Descendants().Single(e => (string)e.Attribute("r") == "A3");
            Assert.AreEqual("s", (string)totalsCell.Attribute("t"));
        }
    }

    [TestCase("<x:t>Total</x:t>")]
    [TestCase("<x:r><x:rPr><x:b/></x:rPr><x:t>To</x:t></x:r><x:r><x:t>tal</x:t></x:r>")]
    public void Totals_label_of_a_file_can_be_an_inline_text(string content)
    {
        using var wb = new XLWorkbook();
        var table = wb.AddWorksheet().Cell("A1").InsertTable(new[] { new { a = 1 } }, "Data");
        table.ShowTotalsRow = true;
        table.Field("a").TotalsRowLabel = "Total";
        using var stream = new MemoryStream();
        wb.SaveAs(stream);
        PackageEditor.Edit(stream, "xl/worksheets/sheet1.xml", xml =>
        {
            var inline = Regex.Replace(xml, "(<x:c r=\"A3\"[^>]*) t=\"s\"([^>]*>).*?</x:c>", $"$1 t=\"inlineStr\"$2<x:is>{content}</x:is></x:c>");
            Assert.AreNotEqual(xml, inline);
            return inline;
        });

        using var loaded = new XLWorkbook(stream);
        var cell = (XLCell)loaded.Worksheet(1).Cell("A3");
        Assert.AreEqual(content.Contains("<x:b/>"), cell.HasRichText);
        using var saved = new MemoryStream();
        loaded.SaveAs(saved);
        using var savedWb = new XLWorkbook(saved);

        Assert.AreEqual("Total", savedWb.Worksheet(1).Table("Data").Field("a").TotalsRowLabel);
        Assert.AreEqual("Total", savedWb.Worksheet(1).Cell("A3").Value);
        Assert.AreEqual(cell.RichText, ((XLCell)savedWb.Worksheet(1).Cell("A3")).RichText);
        Assert.IsTrue(savedWb.Worksheet(1).Cell("A3").ShareString);
    }

    [Test]
    [Issue("246")]
    public void Header_cell_with_an_inline_text_keeps_its_content([Values] bool create)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertTable(new[] { new { a = 1 } }, "Data");
        ws.Cell("A1").ShareString = false;
        (create ? ws.Cell("A1").CreateRichText() : ws.Cell("A1").GetRichText()).SetBold();

        using var stream = new MemoryStream();
        wb.SaveAs(stream);
        using var loaded = new XLWorkbook(stream);

        Assert.AreEqual("a", loaded.Worksheet(1).Cell("A1").Value);
        Assert.IsTrue(loaded.Worksheet(1).Cell("A1").GetRichText().First().Bold);
    }

    [Test]
    public void Inline_rich_text_in_a_data_table_keeps_its_formats()
    {
        using var wb = new XLWorkbook();
        var ws = (XLWorksheet)wb.AddWorksheet();
        ws.Cell("D1").CreateRichText().AddText("rich").SetBold();
        var content = ws.Cell("D1").RichText;
        ws.Cell("A1").Value = 1;
        ws.Cell("A1").Formula = XLCellFormula.DataTable1D(Area.Parse("A1:B1"), new Point(9, 9), false, true);
        ws.Internals.CellsCollection.ValueSlice.SetRichText(new Point(1, 2), content);
        ws.Cell("B1").ShareString = false;

        using var stream = new MemoryStream();
        wb.SaveAs(stream);
        using var loaded = new XLWorkbook(stream);

        Assert.AreEqual(content, ((XLCell)loaded.Worksheet(1).Cell("B1")).RichText);
        Assert.IsFalse(loaded.Worksheet(1).Cell("B1").HasRichText);
    }

    [Test]
    public void Object_does_not_write_over_a_different_rich_text([Values] bool isFormula, [Values("other object", "sort")] string change)
    {
        using var wb = new XLWorkbook();
        var cell = CreateTextCell(wb, isFormula);
        var ws = cell.Worksheet;
        var richText = cell.GetRichText();
        richText.AddText("x");
        richText.AddText("x").SetBold();
        if (change == "sort")
        {
            ws.Cell("A2").CreateRichText().AddText("first");
            ws.Range("A1:A2").Sort();
        }
        else
        {
            cell.GetRichText().AddText("y");
        }

        var content = ((XLCell)cell).RichText;
        Assert.Throws<InvalidOperationException>(() => richText.AddText("z"));
        Assert.Throws<InvalidOperationException>(() => richText.SetItalic());

        Assert.AreEqual(content, ((XLCell)cell).RichText);
        Assert.AreEqual("textxx", richText.Text);
    }

    [Test]
    [Issue("246")]
    public void Copy_of_a_cell_keeps_its_content()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").FormulaA1 = "1+1";
        var richText = ws.Cell("A1").GetRichText();

        ws.Cell("A1").CopyTo("B1");
        richText.AddText("bold").SetBold();
        ws.Cell("A1").CopyTo("C1");
        wb.RecalculateAllFormulas();

        Assert.AreEqual("1+1", ws.Cell("B1").FormulaA1);
        Assert.AreEqual(2, ws.Cell("B1").Value);
        Assert.IsFalse(ws.Cell("C1").HasFormula);
        Assert.AreEqual("2bold", ws.Cell("C1").Value);
        Assert.IsTrue(ws.Cell("C1").GetRichText().Last().Bold);
    }

    [Test]
    [Issue("246")]
    public void Rich_text_of_a_loaded_formula_replaces_it([Values] bool create)
    {
        using var stream = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            wb.AddWorksheet().Cell("A1").FormulaA1 = "\"te\"&\"xt\"";
            wb.SaveAs(stream, new SaveOptions { EvaluateFormulasBeforeSaving = true });
        }

        using var loaded = new XLWorkbook(stream);
        var cell = loaded.Worksheet(1).Cell("A1");
        Assert.IsFalse(cell.HasRichText);
        Assert.AreEqual("text", cell.GetRichText().Text);
        Assert.IsTrue(cell.HasFormula);

        ChangeText(cell, create);

        using var saved = new MemoryStream();
        loaded.SaveAs(saved);
        using var result = new XLWorkbook(saved);
        cell = result.Worksheet(1).Cell("A1");
        Assert.IsFalse(cell.HasFormula);
        Assert.AreEqual("textbold", cell.Value);
        Assert.IsTrue(cell.GetRichText().Last().Bold);
    }

    private static IXLWorksheet CreateSpill(XLWorkbook wb)
    {
        var ws = wb.AddWorksheet();
        for (var row = 1; row <= 3; ++row)
            ws.Cell(row, 1).Value = row;

        ws.Cell("C1").SetDynamicFormulaA1("A1:A3");
        return ws;
    }

    private static IXLCell CreateTextCell(XLWorkbook wb, bool isFormula)
    {
        var cell = wb.AddWorksheet().Cell("A1");
        if (isFormula)
            cell.FormulaA1 = "\"te\"&\"xt\"";
        else
            cell.Value = "text";

        return cell;
    }

    private static void ChangeText(IXLCell cell, bool create)
    {
        (create ? cell.CreateRichText() : cell.GetRichText()).AddText("bold").SetBold();
    }
}
