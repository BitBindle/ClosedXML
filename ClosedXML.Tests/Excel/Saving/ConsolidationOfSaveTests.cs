using System;
using System.IO;
using System.Linq;
using ClosedXML.Excel;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using NUnit.Framework;
using OfficeExcel = DocumentFormat.OpenXml.Office.Excel;
using X14 = DocumentFormat.OpenXml.Office2010.Excel;

namespace ClosedXML.Tests.Excel.Saving;

/// <summary>
/// The consolidation of the conditional formats and of the data validations changes only the file. The user can have
/// references to the objects of the workbook.
/// </summary>
[TestFixture]
public class ConsolidationOfSaveTests
{
    private const string SheetPart = "xl/worksheets/sheet1.xml";
    private const string StylesPart = "xl/styles.xml";

    [Test]
    [Issue("279")]
    public void Style_from_before_a_save_changes_the_conditional_format([Values] bool consolidate)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var style = ws.Range("A1:A2").AddConditionalFormat().WhenIsBlank();
        style.Fill.BackgroundColor = XLColor.Red;
        Save(wb, consolidate);

        style.Fill.BackgroundColor = XLColor.Blue;

        Assert.AreEqual(XLColor.Blue, ws.ConditionalFormats.Single().Style.Fill.BackgroundColor);
        using var saved = Save(wb, consolidate);
        StringAssert.Contains("FF0000FF", PackageEditor.ReadElements(saved, StylesPart, "dxf").Single());
    }

    [Test]
    [Issue("279")]
    public void Save_keeps_the_conditional_formats_of_the_workbook()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        foreach (var address in new[] { "A2:A3", "C1:C3", "A1:A1" })
            ws.Range(address).AddConditionalFormat().WhenEquals("=$E$1").Fill.SetBackgroundColor(XLColor.Red);

        var formats = ws.ConditionalFormats.ToList();
        using var first = Save(wb, true);
        Assert.AreEqual(new[] { "A1:A3 C1:C3" }, GetReferences(first, "conditionalFormatting"));
        Assert.AreEqual(formats, ws.ConditionalFormats.ToList());
        Assert.AreEqual(new[] { "A2:A3", "C1:C3", "A1:A1" }, formats.Select(format => format.Range.RangeAddress.ToString()));
        Assert.AreEqual(new[] { "$E$1", "$E$1", "$E$1" }, formats.Select(format => format.Values[1].Value));

        // The format that the file does not have by itself still belongs to the sheet.
        formats[2].Style.Fill.BackgroundColor = XLColor.Blue;
        formats[1].SetStopIfTrue();
        using var second = Save(wb, true);
        Assert.AreEqual(new[] { "A2:A3", "C1:C3", "A1" }, GetReferences(second, "conditionalFormatting").Select(text => text.Replace("A1:A1", "A1")));
    }

    [Test]
    [Issue("279")]
    public void Save_keeps_the_data_validations_of_the_workbook()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        foreach (var address in new[] { "A2:A3", "C1:C3", "A1:A1" })
            ws.Range(address).CreateDataValidation().WholeNumber.EqualTo("=" + ws.Range(address).FirstCell().CellRight(4).Address);

        // A file can not have this rule.
        var emptyRule = ws.Range("H1:H2").CreateDataValidation();
        emptyRule.ClearRanges();

        var validations = ws.DataValidations.ToList();
        using var first = Save(wb, true);
        Assert.AreEqual(1, GetReferences(first, "dataValidation").Length);
        Assert.AreEqual(validations, ws.DataValidations.ToList());
        Assert.AreEqual(new[] { "A2:A3", "C1:C3", "A1:A1", "" }, validations.Select(dv => string.Concat(dv.Ranges.Select(range => range.RangeAddress))));
        Assert.AreEqual(new[] { "=E2", "=G1", "=E1", "" }, validations.Select(dv => dv.Value));

        validations[2].ErrorMessage = "Changed";
        validations[1].AddRange(ws.Range("D1:D3"));
        validations[1].IgnoreBlanks = false;
        using var second = Save(wb, true);
        Assert.AreEqual(new[] { "A2:A3", "C1:D3", "A1:A1" }, GetReferences(second, "dataValidation"));
    }

    [Test]
    [Issue("279")]
    public void Failed_save_does_not_consolidate_the_workbook()
    {
        using var original = new MemoryStream();
        using (var emptyWb = new XLWorkbook())
        {
            emptyWb.AddWorksheet();
            emptyWb.SaveAs(original);
        }

        using (var package = SpreadsheetDocument.Open(original, true))
        {
            // The attribute makes the validation fail. The save creates all parts before the validation.
            var fileVersion = new FileVersion();
            fileVersion.SetAttribute(new OpenXmlAttribute("wrong", string.Empty, "1"));
            package.WorkbookPart!.Workbook!.InsertAt(fileVersion, 0);
            package.WorkbookPart.Workbook.Save();
        }

        using var wb = new XLWorkbook(original);
        var ws = wb.Worksheet(1);
        foreach (var address in new[] { "A1:A2", "A3:A4" })
        {
            ws.Range(address).AddConditionalFormat().WhenIsBlank().Fill.SetBackgroundColor(XLColor.Red);
            ws.Range(address).CreateDataValidation().WholeNumber.EqualTo(1);
        }

        var formats = ws.ConditionalFormats.ToList();
        var validations = ws.DataValidations.ToList();

        Assert.Throws<ApplicationException>(() => Save(wb, true));

        Assert.AreEqual(formats, ws.ConditionalFormats.ToList());
        Assert.AreEqual(validations, ws.DataValidations.ToList());
    }

    /// <summary>
    /// The formats 1, 2 and 4 are equal. The rule of the extension list has a place between the formats 3 and 4, but it has
    /// other cells. Thus the file has one format for the formats 1, 2 and 4.
    /// </summary>
    [Test]
    [Issue("279")]
    public void Consolidated_format_keeps_its_place_after_the_rule_of_the_extension_list()
    {
        using var original = CreateFileWithExtensionRule();
        using var wb = new XLWorkbook(original);
        var formats = wb.Worksheet(1).ConditionalFormats.ToList();
        for (var i = 0; i < 2; i++)
        {
            using var saved = Save(wb, true);
            Assert.AreEqual(new[] { "A1:A3", "B1:B1", "ext" }, GetOrder(saved));
        }

        // The format is now in the cells of the rule of the extension list, so its place is important.
        formats[3].Range = wb.Worksheet(1).Range("F1:F1");
        for (var i = 0; i < 2; i++)
        {
            using var saved = Save(wb, true);
            Assert.AreEqual(new[] { "A1:A2", "B1:B1", "ext", "F1:F1" }, GetOrder(saved));
        }

        using var separate = Save(wb, false);
        Assert.AreEqual(new[] { "A1:A1", "A2:A2", "B1:B1", "ext", "F1:F1" }, GetOrder(separate));
    }

    private static MemoryStream CreateFileWithExtensionRule()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        foreach (var (address, value) in new[] { ("A1", 1), ("A2", 1), ("B1", 2), ("A3", 1) })
            ws.Range(address).AddConditionalFormat().WhenEquals(value).Fill.SetBackgroundColor(XLColor.Red);

        var file = Save(wb, false);
        using var package = SpreadsheetDocument.Open(file, true);
        var worksheet = package.WorkbookPart!.WorksheetParts.Single().Worksheet!;
        worksheet.Descendants<ConditionalFormattingRule>().Single(rule => rule.Priority!.Value == 4).Priority = 5;
        var rule = new X14.ConditionalFormattingRule(new OfficeExcel.Formula("F1=1"))
        {
            Type = ConditionalFormatValues.Expression,
            Priority = 4,
            Id = "{AAAAAAAA-2222-3333-4444-555555555555}"
        };
        var formattings = new X14.ConditionalFormattings(new X14.ConditionalFormatting(rule, new OfficeExcel.ReferenceSequence("F1")));
        worksheet.Append(new WorksheetExtensionList(new WorksheetExtension(formattings) { Uri = "{78C0D931-6437-407d-A8EE-F0AAD7539E65}" }));
        worksheet.Save();
        return file;
    }

    /// <summary>
    /// Get the areas of the rules in the order of the priority. A rule of the extension list has the name <c>ext</c>.
    /// </summary>
    private static string[] GetOrder(MemoryStream file)
    {
        using var package = SpreadsheetDocument.Open(file, false);
        var worksheet = package.WorkbookPart!.WorksheetParts.Single().Worksheet!;
        return worksheet.Descendants<ConditionalFormattingRule>()
            .Select(rule => (Name: ((ConditionalFormatting)rule.Parent!).SequenceOfReferences!.InnerText!, Priority: rule.Priority!.Value))
            .Append((Name: "ext", Priority: worksheet.Descendants<X14.ConditionalFormattingRule>().Single().Priority!.Value))
            .OrderBy(rule => rule.Priority)
            .Select(rule => rule.Name)
            .ToArray();
    }

    private static MemoryStream Save(XLWorkbook wb, bool consolidate)
    {
        var stream = new MemoryStream();
        wb.SaveAs(stream, new SaveOptions { ConsolidateConditionalFormatRanges = consolidate, ConsolidateDataValidationRanges = consolidate, ValidatePackage = true });
        return stream;
    }

    private static string[] GetReferences(MemoryStream file, string element)
    {
        var name = System.Xml.Linq.XName.Get(element, PackageEditor.Main);
        return PackageEditor.Read(file, SheetPart).Descendants(name).Select(e => e.Attribute("sqref")!.Value).ToArray();
    }
}
