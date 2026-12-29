using System;
using ClosedXML.Excel;
using ClosedXML.Utils;
using DocumentFormat.OpenXml.Spreadsheet;
using NUnit.Framework;

namespace ClosedXML.Tests.Utils;

/// <summary>
/// Test of <see cref="OpenXmlHelper"/>.
/// </summary>
[TestFixture]
internal class OpenXmlHelperTests
{
    [Test]
    public void Font_elements_without_value_use_default_values()
    {
        using var wb = new XLWorkbook();
        var richText = wb.AddWorksheet().Cell("A1").CreateRichText().AddText("A");
        var source = new RunProperties(
            new Bold(),
            new Italic { Val = false },
            new Underline(),
            new VerticalTextAlignment(),
            new FontScheme());
        richText.SetVerticalAlignment(XLFontVerticalTextAlignmentValues.Superscript);
        richText.SetFontScheme(XLFontScheme.Major);

        OpenXmlHelper.LoadFont(source, richText);

        Assert.That(richText.Bold, Is.True);
        Assert.That(richText.Italic, Is.False);
        Assert.That(richText.Shadow, Is.False);
        Assert.That(richText.Underline, Is.EqualTo(XLFontUnderlineValues.Single));
        Assert.That(richText.VerticalAlignment, Is.EqualTo(XLFontVerticalTextAlignmentValues.Baseline));
        Assert.That(richText.FontScheme, Is.EqualTo(XLFontScheme.None));
    }

    [TestCase(0u, 0)]
    [TestCase(90u, 90)]
    [TestCase(135u, -45)]
    [TestCase(180u, -90)]
    [TestCase(255u, 255)]
    public void Rotation_above_90_degrees_is_rotation_below_horizontal(uint textRotation, int expected)
    {
        Assert.That(OpenXmlHelper.NormalizeRotation(textRotation), Is.EqualTo(expected));
    }

    [TestCase(181u)]
    [TestCase(254u)]
    [TestCase(256u)]
    public void Rotation_must_be_angle_or_vertical_text(uint textRotation)
    {
        Assert.Throws<ArgumentOutOfRangeException>(() => OpenXmlHelper.NormalizeRotation(textRotation));
    }

    [Test]
    public void Conversion_to_OpenXml_color_needs_color()
    {
        Assert.Throws<ArgumentNullException>(() => new Color().FromClosedXMLColor<Color>(null!));
        Assert.Throws<ArgumentNullException>(() => new DocumentFormat.OpenXml.Office2010.Excel.Color().FromClosedXMLColor<DocumentFormat.OpenXml.Office2010.Excel.Color>(null!));
    }
}
