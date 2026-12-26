using System.Globalization;
using System.IO;
using ClosedXML.Excel;
using ClosedXML.Tests.Utils;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

[TestFixture]
[SetCulture("ja-JP")]
public class PhoneticFunctionTests
{
    // Recorded results of Excel
    [TestCase("PHONETIC(A1:A2)", "ab")]
    [TestCase("PHONETIC(A3)", "")] // A number
    [TestCase("PHONETIC(A4)", "")] // A blank cell
    [TestCase("PHONETIC(A5)", "")] // An error
    [TestCase("PHONETIC(A6)", "")] // A logical value
    [TestCase("PHONETIC(A7)", "テスト")] // A text without phonetics
    [Issue("338")]
    public void Phonetic_gets_the_text_of_cells_without_phonetics(string formula, string expected)
    {
        foreach (var culture in new[] { "ja-JP", "ko-KR", "zh-CN", "zh-TW" })
        {
            using var _ = new CultureScope(culture);
            using var wb = CreateWorkbook();
            Assert.AreEqual(expected, wb.Worksheet(1).Evaluate(formula).GetText());
        }
    }

    [TestCase("en-US")]
    [TestCase("de-DE")]
    [TestCase("th-TH")]
    [Issue("338")]
    public void Phonetic_is_not_available_in_a_language_without_phonetics(string culture)
    {
        using var _ = new CultureScope(culture);
        using var wb = CreateWorkbook();
        Assert.AreEqual(XLError.NoValueAvailable, wb.Worksheet(1).Evaluate("PHONETIC(A1)"));
    }

    // Excel does not accept a formula with a text. The page of Microsoft has the result for a union.
    [TestCase("PHONETIC(\"a\")", XLError.IncompatibleValue)]
    [TestCase("PHONETIC((A1,A2))", XLError.NoValueAvailable)]
    [TestCase("PHONETIC(1/0)", XLError.DivisionByZero)]
    [TestCase("PHONETIC(C1:C2)", XLError.IncompatibleValue)] // The result is too long
    [Issue("338")]
    public void Phonetic_needs_one_range(string formula, XLError expected)
    {
        using var wb = CreateWorkbook();
        var ws = wb.Worksheet(1);
        ws.Cells("C1:C2").Value = new string('a', 20_000);
        Assert.AreEqual(expected, ws.Evaluate(formula));
    }

    [TestCase(XLPhoneticType.FullWidthKatakana, "トウキョウ都ガヽ")]
    [TestCase(XLPhoneticType.Hiragana, "とうきょう都がゝ")]
    [TestCase(XLPhoneticType.HalfWidthKatakana, "ﾄｳｷｮｳ都ｶﾞヽ")]
    [TestCase(XLPhoneticType.NoConversion, "とウｷｮｳ都ｶﾞヽ")]
    [Issue("338")]
    public void Phonetics_replace_their_characters_with_the_kana_of_the_type(XLPhoneticType type, string expected)
    {
        using var stream = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet();
            var text = ws.Cell("A1").CreateRichText();
            text.AddText("東京都画");
            text.Phonetics.Add("とウｷｮｳ", 0, 2).Add("ｶﾞヽ", 3, 4).SetType(type);
            ws.Cell("B1").FormulaA1 = "PHONETIC(A1)";
            Assert.AreEqual(expected, ws.Cell("B1").Value.GetText());
            wb.SaveAs(stream);
        }

        using var loaded = new XLWorkbook(stream);
        loaded.RecalculateAllFormulas();
        Assert.AreEqual(expected, loaded.Worksheet(1).Cell("B1").Value.GetText());
    }

    [Test]
    [Issue("338")]
    public void Half_width_phonetics_that_are_too_long_are_an_error()
    {
        using var wb = new XLWorkbook();
        var text = wb.AddWorksheet().Cell("A1").CreateRichText();
        text.AddText("東京");

        // Each character has two half-width characters.
        text.Phonetics.Add(new string('ガ', 20_000), 0, 2).SetType(XLPhoneticType.HalfWidthKatakana);

        Assert.AreEqual(XLError.IncompatibleValue, wb.Worksheet(1).Evaluate("PHONETIC(A1)"));
    }

    [Test]
    [Issue("338")]
    public void Change_of_the_phonetics_changes_the_result()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var text = ws.Cell("A1").CreateRichText();
        text.AddText("東京");
        ws.Cell("B1").FormulaA1 = "PHONETIC(A:A)";
        Assert.AreEqual("東京", ws.Cell("B1").Value.GetText());

        text.Phonetics.Add("トウキョウ", 0, 2);
        Assert.AreEqual("トウキョウ", ws.Cell("B1").Value.GetText());

        text.Phonetics.Type = XLPhoneticType.Hiragana;
        Assert.AreEqual("とうきょう", ws.Cell("B1").Value.GetText());

        // The result of a formula has no phonetics.
        ws.Cell("A1").FormulaA1 = "\"東\"&\"京\"";
        Assert.AreEqual("東京", ws.Cell("B1").Value.GetText());
    }

    // The element with the properties of the phonetics is optional in a file.
    [Test]
    [Issue("338")]
    public void File_can_have_phonetics_without_properties()
    {
        using var wb = new XLWorkbook();
        wb.AddWorksheet().Cell("A1").Value = "東京";
        using var file = PackageEditor.Save(wb);
        const string text = "<x:t>東京</x:t>";
        using var edited = PackageEditor.Edit(file, "xl/sharedStrings.xml", xml =>
        {
            StringAssert.Contains(text, xml);
            return xml.Replace(text, text + "<x:rPh sb=\"0\" eb=\"2\"><x:t>トウキョウ</x:t></x:rPh>");
        });

        using var loaded = new XLWorkbook(edited);
        Assert.AreEqual("トウキョウ", loaded.Worksheet(1).Evaluate("PHONETIC(A1)"));

        using var savedFile = PackageEditor.Save(loaded);
        using var saved = new XLWorkbook(savedFile);
        Assert.AreEqual("トウキョウ", saved.Worksheet(1).Evaluate("PHONETIC(A1)"));
    }

    private static XLWorkbook CreateWorkbook()
    {
        var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = "a";
        ws.Cell("A2").Value = "b";
        ws.Cell("A3").Value = 42;
        ws.Cell("A5").FormulaA1 = "NA()";
        ws.Cell("A6").Value = true;
        ws.Cell("A7").Value = "テスト";
        return wb;
    }

    private readonly struct CultureScope : System.IDisposable
    {
        private readonly CultureInfo _culture;

        public CultureScope(string culture)
        {
            _culture = CultureInfo.CurrentCulture;
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture);
        }

        public void Dispose() => CultureInfo.CurrentCulture = _culture;
    }
}
