using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.RichText;

/// <summary>
/// Tests of the result of <see cref="IXLFormattedText{T}.Substring(int, int)"/>.
/// </summary>
[TestFixture]
internal class RichTextPartTests
{
    [Test]
    [Issue("273")]
    public void Change_of_a_part_applies_after_a_later_split()
    {
        using var wb = new XLWorkbook();
        var cell = CreateCell(wb, "text");
        var richText = cell.GetRichText();
        var part = richText.Substring(0, 3);
        _ = richText.Substring(0, 1);

        part.SetBold();

        Assert.AreEqual("t:B|ex:B|t:", Describe(cell));
        Assert.AreEqual("t|ex", string.Join("|", part.Select(s => s.Text)));
        Assert.AreEqual("tex", part.Text);
        Assert.AreEqual(2, part.Count);
        Assert.AreEqual(3, part.Length);
    }

    [Test]
    [Issue("273")]
    public void Part_of_a_part_changes_the_cell()
    {
        using var wb = new XLWorkbook();
        var cell = CreateCell(wb, "text");

        cell.GetRichText().Substring(0, 3).Substring(0, 1).SetBold();
        cell.GetRichText().Substring(1).Substring(1).Substring(1).SetItalic();

        Assert.AreEqual("t:B|e:|x:|t:I", Describe(cell));
    }

    [Test]
    [Issue("273")]
    public void Change_of_a_split_string_changes_all_its_properties()
    {
        using var wb = new XLWorkbook();
        var cell = CreateCell(wb, "text");
        var richText = cell.GetRichText();
        var split = richText.First();
        for (var i = 0; i < 4; ++i)
            _ = richText.Substring(i, 1);

        split.SetBold().SetItalic().SetUnderline().SetStrikethrough().SetShadow().SetFontSize(20).SetFontColor(XLColor.Red).SetFontName("Arial")
            .SetVerticalAlignment(XLFontVerticalTextAlignmentValues.Superscript).SetFontFamilyNumbering(XLFontFamilyNumberingValues.Swiss)
            .SetFontCharSet(XLFontCharSet.Greek).SetFontScheme(XLFontScheme.Minor);

        Assert.AreEqual(4, cell.GetRichText().Count);
        foreach (var font in cell.GetRichText().Append(split))
        {
            Assert.IsTrue(font.Bold && font.Italic && font.Strikethrough && font.Shadow);
            Assert.AreEqual(XLFontUnderlineValues.Single, font.Underline);
            Assert.AreEqual(20, font.FontSize);
            Assert.AreEqual(XLColor.Red, font.FontColor);
            Assert.AreEqual("Arial", font.FontName);
            Assert.AreEqual(XLFontVerticalTextAlignmentValues.Superscript, font.VerticalAlignment);
            Assert.AreEqual(XLFontFamilyNumberingValues.Swiss, font.FontFamilyNumbering);
            Assert.AreEqual(XLFontCharSet.Greek, font.FontCharSet);
            Assert.AreEqual(XLFontScheme.Minor, font.FontScheme);
        }
    }

    [Test]
    [Issue("273")]
    public void Format_of_a_part_changes_all_its_strings()
    {
        using var wb = new XLWorkbook();
        var cell = CreateCell(wb, "text");
        var richText = cell.GetRichText();
        var part = richText.Substring(0, 3);
        _ = richText.Substring(0, 1);

        part.SetUnderline(XLFontUnderlineValues.Double).SetStrikethrough().SetShadow().SetFontColor(XLColor.Red).SetFontName("Arial")
            .SetVerticalAlignment(XLFontVerticalTextAlignmentValues.Subscript).SetFontFamilyNumbering(XLFontFamilyNumberingValues.Swiss);

        var strings = cell.GetRichText().ToList();
        Assert.AreEqual("t|ex|t", string.Join("|", strings.Select(s => s.Text)));
        Assert.AreEqual(new[] { true, true, false }, strings.Select(s => s.Underline == XLFontUnderlineValues.Double));
        Assert.AreEqual(new[] { true, true, false }, strings.Select(s => s.Strikethrough));
        Assert.AreEqual(new[] { true, true, false }, strings.Select(s => s.Shadow));
        Assert.AreEqual(new[] { true, true, false }, strings.Select(s => s.FontColor.Equals(XLColor.Red)));
        Assert.AreEqual(new[] { true, true, false }, strings.Select(s => s.FontName == "Arial"));
        Assert.AreEqual(new[] { true, true, false }, strings.Select(s => s.VerticalAlignment == XLFontVerticalTextAlignmentValues.Subscript));
        Assert.AreEqual(XLFontFamilyNumberingValues.Swiss, strings[1].FontFamilyNumbering);
    }

    [Test]
    [Issue("273")]
    public void Text_of_a_split_string_is_the_text_of_its_parts()
    {
        using var wb = new XLWorkbook();
        var cell = CreateCell(wb, "text");
        var richText = cell.GetRichText();
        var split = richText.First();
        var part = richText.Substring(1, 2);

        // The same text is not a change.
        split.Text = "text";
        Assert.Throws<ArgumentNullException>(() => split.Text = null);
        part.First().Text = "EX";

        Assert.AreEqual("tEXt", split.Text);
        Assert.AreEqual("tEXt", cell.Value);
        Assert.Throws<InvalidOperationException>(() => split.Text = "text");
        Assert.AreEqual("tEXt", cell.Value);

        // The new string is after all parts.
        split.AddText("!");
        part.First().AddText("?");
        Assert.AreEqual("tEXt!?", cell.Value);
    }

    private static readonly Dictionary<string, Action<IXLFormattedText<IXLRichText>>> RefusedChanges = new()
    {
        { "AddText", part => part.AddText("x") },
        { "AddText with font", part => part.AddText("x", new XLWorkbook().Style.Font) },
        { "AddNewLine", part => part.AddNewLine() },
        { "ClearText", part => part.ClearText() },
        { "CopyFrom", part => part.CopyFrom(part) },
        { "Phonetics add", part => part.Phonetics.Add("ph", 0, 1) },
        { "Phonetics format", part => part.Phonetics.SetBold() },
        { "Phonetics type", part => part.Phonetics.Type = XLPhoneticType.Hiragana },
        { "Phonetics ClearText", part => part.Phonetics.ClearText() },
    };

    private static IEnumerable<string> RefusedChangeNames => RefusedChanges.Keys;

    [Test]
    [Issue("273")]
    public void Part_refuses_a_change_that_the_cell_does_not_get([ValueSource(nameof(RefusedChangeNames))] string change, [Values] bool isWholeText)
    {
        using var wb = new XLWorkbook();
        var cell = CreateCell(wb, "text");
        cell.GetRichText().Phonetics.Add("ph", 0, 4);
        var content = cell.RichText;
        var part = isWholeText ? cell.GetRichText().Substring(0) : cell.GetRichText().Substring(0, 2);
        Assert.IsFalse(part.HasPhonetics);

        Assert.Throws<InvalidOperationException>(() => RefusedChanges[change](part));

        Assert.AreEqual(isWholeText ? "text" : "te", part.Text);
        Assert.AreEqual(1, part.Count);
        Assert.AreEqual(0, part.Phonetics.Count);
        Assert.IsFalse(part.Phonetics.Bold);
        Assert.AreSame(content, cell.RichText);
        part.SetBold();
        Assert.AreEqual(isWholeText ? "text:B" : "te:B|xt:", Describe(cell));
    }

    [Test]
    [Issue("273")]
    public void ClearFont_of_a_part_changes_only_its_characters()
    {
        using var wb = new XLWorkbook();
        var cell = CreateCell(wb, "text");
        cell.Style.Font.FontSize = 15;
        var richText = cell.GetRichText();
        richText.SetBold().SetFontSize(20);
        var part = richText.Substring(1, 2);
        _ = richText.Substring(2);

        Assert.AreSame(part, part.ClearFont());

        Assert.AreEqual("t:B|e:|x:|t:B", Describe(cell));
        Assert.AreEqual("20,15,15,20", string.Join(",", cell.GetRichText().Select(s => s.FontSize)));

        // The strings of the part are still in the cell.
        part.SetItalic();
        Assert.AreEqual("t:B|e:I|x:I|t:B", Describe(cell));
    }

    [Test]
    [Issue("273")]
    public void ClearFont_of_the_whole_text_keeps_the_parts([Values("text", "formula")] string kind)
    {
        using var wb = new XLWorkbook();
        var cell = CreateCell(wb, "text");
        if (kind == "formula")
            cell.FormulaA1 = "\"te\"&\"xt\"";

        var richText = cell.GetRichText();
        var old = richText.First();
        var part = richText.Substring(0, 2);
        richText.SetBold().SetFontSize(20);

        richText.ClearFont();

        Assert.AreEqual("te:|xt:", Describe(cell));
        Assert.IsTrue(cell.GetRichText().All(s => s.FontSize == cell.Style.Font.FontSize));
        part.SetBold();
        Assert.AreEqual("te:B|xt:", Describe(cell));
        old.SetItalic();
        Assert.AreEqual("te:BI|xt:I", Describe(cell));
    }

    [Test]
    [Issue("273")]
    public void ClearFont_that_the_cell_refuses_keeps_the_fonts()
    {
        using var wb = new XLWorkbook();
        var cell = wb.AddWorksheet().Cell("A1");
        var richText = cell.CreateRichText();
        richText.AddText("bold").SetBold();
        richText.AddText("italic").SetItalic();
        cell.Value = "new";

        Assert.Throws<InvalidOperationException>(() => richText.ClearFont());

        Assert.IsTrue(richText.First().Bold);
        Assert.IsTrue(richText.Last().Italic);
        Assert.AreEqual("new", cell.Value);
    }

    [Test]
    [Issue("273")]
    public void ClearFont_of_an_empty_text_replaces_the_formula()
    {
        using var wb = new XLWorkbook();
        var cell = CreateCell(wb, "text");
        cell.FormulaA1 = "\"\"";

        cell.GetRichText().ClearFont();

        Assert.IsFalse(cell.HasFormula);
        Assert.IsTrue(cell.HasRichText);
    }

    [TestCase(-1, 2)]
    [TestCase(-1, 1)]
    [TestCase(0, 5)]
    [TestCase(2, 3)]
    [TestCase(4, 1)]
    [TestCase(0, 0)]
    [TestCase(0, -1)]
    [TestCase(1, int.MaxValue)]
    [Issue("273")]
    public void Substring_outside_of_the_text_throws(int index, int length)
    {
        using var wb = new XLWorkbook();
        var richText = CreateCell(wb, "text").GetRichText();

        Assert.Throws<IndexOutOfRangeException>(() => richText.Substring(index, length));

        Assert.AreEqual(1, richText.Count);
    }

    [Test]
    [Issue("273")]
    public void Substring_gives_each_part_of_the_text()
    {
        using var wb = new XLWorkbook();
        var richText = CreateCell(wb, "text").GetRichText();
        for (var index = 0; index < 4; ++index)
        {
            Assert.AreEqual("text"[index..], richText.Substring(index).Text);
            for (var length = 1; length <= 4 - index; ++length)
                Assert.AreEqual("text".Substring(index, length), richText.Substring(index, length).Text);
        }

        Assert.Throws<IndexOutOfRangeException>(() => richText.Substring(4));
        Assert.Throws<IndexOutOfRangeException>(() => richText.Substring(-1));
    }

    [Test]
    [Issue("273")]
    public void Part_can_be_the_source_of_a_copy()
    {
        using var wb = new XLWorkbook();
        var cell = CreateCell(wb, "text");
        var target = (XLCell)cell.CellRight();
        var part = cell.GetRichText().Substring(1, 2).SetBold();

        target.GetRichText().CopyFrom((IXLFormattedText<IXLRichText>)part);

        Assert.AreEqual("ex:B", Describe(target));
        Assert.IsTrue(part.Equals(cell.GetRichText().Substring(1, 2)));
        Assert.IsFalse(part.Equals(cell.GetRichText().Substring(2, 2)));
    }

    [Test]
    [Issue("273")]
    public void Part_of_a_comment_changes_the_comment()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var comment = ws.Cell("A1").CreateComment();
        comment.AddText("text").SetFontSize(20).SetItalic();
        var part = comment.Substring(0, 3);

        comment.Substring(0, 3).Substring(0, 1).SetBold();
        part.Substring(1, 1).ClearFont();
        part.SetUnderline();
        Assert.Throws<InvalidOperationException>(() => part.ClearText());
        Assert.Throws<InvalidOperationException>(() => part.AddText("x"));

        using var stream = new MemoryStream();
        wb.SaveAs(stream);
        using var loaded = new XLWorkbook(stream);
        foreach (var sheet in new[] { ws, loaded.Worksheet(1) })
        {
            var strings = sheet.Cell("A1").GetComment().ToList();
            Assert.AreEqual("t|e|x|t", string.Join("|", strings.Select(s => s.Text)));
            Assert.AreEqual("True,False,False,False", string.Join(",", strings.Select(s => s.Bold)));
            Assert.AreEqual("True,False,True,True", string.Join(",", strings.Select(s => s.Italic)));
            Assert.AreEqual("20,9,20,20", string.Join(",", strings.Select(s => s.FontSize)));
            Assert.AreEqual("Single,Single,Single,None", string.Join(",", strings.Select(s => s.Underline)));
        }
    }

    [Test]
    [Issue("273")]
    public void Parts_give_the_formats_to_the_correct_characters([Range(1, 20)] int seed)
    {
        const string text = "The text of the cell";
        var random = new Random(seed);
        using var wb = new XLWorkbook();
        var cell = CreateCell(wb, text);
        var richText = cell.GetRichText();

        // Each object keeps the range of its characters, also after later splits.
        var parts = new List<(int Start, IXLFormattedText<IXLRichText> Part)> { (0, richText) };
        var strings = new List<(int Start, IXLRichString Text)> { (0, richText.First()) };
        var sizes = Enumerable.Repeat(richText.First().FontSize, text.Length).ToArray();
        for (var i = 0; i < 100; ++i)
        {
            var (start, part) = parts[random.Next(parts.Count)];
            var index = random.Next(part.Length);
            var length = random.Next(1, part.Length - index + 1);
            var newPart = part.Substring(index, length);
            Assert.AreEqual(text.Substring(start + index, length), newPart.Text);
            parts.Add((start + index, newPart));
            strings.Add((start + index, newPart.First()));

            var size = i + 1;
            if (random.Next(2) == 0)
            {
                (start, part) = parts[random.Next(parts.Count)];
                length = part.Length;
                part.SetFontSize(size);
            }
            else
            {
                (start, var richString) = strings[random.Next(strings.Count)];
                length = richString.Text.Length;
                richString.SetFontSize(size);
            }

            Array.Fill(sizes, size, start, length);
            Assert.AreEqual(text, cell.Value);
            Assert.AreEqual(sizes, cell.GetRichText().SelectMany(s => Enumerable.Repeat(s.FontSize, s.Text.Length)));
        }
    }

    [Test]
    [Issue("273")]
    public void String_with_many_splits_changes_all_its_characters()
    {
        using var wb = new XLWorkbook();
        var cell = CreateCell(wb, new string('a', 3000));
        var richText = cell.GetRichText();
        var split = richText.First();
        IXLFormattedText<IXLRichText> rest = richText;
        while (rest.Length > 1)
            rest = rest.Substring(1);

        split.SetBold();

        Assert.AreEqual(3000, split.Text.Length);
        Assert.AreEqual(3000, cell.GetRichText().Count);
        Assert.IsTrue(cell.GetRichText().All(s => s.Bold));
    }

    private static XLCell CreateCell(XLWorkbook wb, string text)
    {
        var cell = (XLCell)wb.AddWorksheet().Cell("A1");
        cell.Value = text;
        return cell;
    }

    private static string Describe(IXLCell cell)
    {
        return string.Join("|", cell.GetRichText().Select(s => $"{s.Text}:{(s.Bold ? "B" : "")}{(s.Italic ? "I" : "")}"));
    }
}
