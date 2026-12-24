using System.Collections.Generic;
using System.IO;
using System.Linq;
using ClosedXML.Excel;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using NUnit.Framework;
using OfficeExcel = DocumentFormat.OpenXml.Office.Excel;
using X14 = DocumentFormat.OpenXml.Office2010.Excel;

namespace ClosedXML.Tests.Excel.ConditionalFormats;

/// <summary>
/// Tests for the rules of the extension list. The load reads only the data bars of the list, and the save keeps the
/// other rules.
/// </summary>
[TestFixture]
public class ConditionalFormatExtensionTests
{
    private const string DataBarId = "{11111111-2222-3333-4444-555555555555}";

    [TestCase(new[] { 2 }, 1, new[] { "ext", "cellIs" })]
    [TestCase(new[] { 1 }, 2, new[] { "cellIs", "ext" })]
    [TestCase(new[] { 1, 5 }, 3, new[] { "cellIs", "ext", "top10" })]
    [TestCase(new[] { 5, 1 }, 3, new[] { "top10", "ext", "cellIs" })]
    [Issue("201")]
    public void Rule_of_extension_list_keeps_its_place_between_the_rules_of_the_sheet(int[] sheetPriorities, int extensionPriority, string[] expected)
    {
        using var original = CreateFile(sheetPriorities, extensionPriority);
        using var wb = new XLWorkbook(original);
        using var first = new MemoryStream();
        wb.SaveAs(first, validate: true);
        Assert.AreEqual(expected, GetRules(first));

        // The next save starts from the package of the last save.
        using var second = new MemoryStream();
        wb.SaveAs(second, validate: true);
        Assert.AreEqual(expected, GetRules(second));

        using var loaded = new XLWorkbook(first);
        using var third = new MemoryStream();
        loaded.SaveAs(third, validate: true);
        Assert.AreEqual(expected, GetRules(third));
    }

    [Test]
    [Issue("201")]
    public void Change_of_the_rules_of_the_sheet_keeps_the_order_with_the_extension_list()
    {
        using var original = CreateFile([1, 3], 2);
        using var wb = new XLWorkbook(original);
        var ws = wb.Worksheet(1);
        ws.Range("A1:A10").AddConditionalFormat().WhenIsUnique().Fill.SetBackgroundColor(XLColor.Yellow);
        using var saved = new MemoryStream();
        wb.SaveAs(saved, validate: true);
        Assert.AreEqual(new[] { "cellIs", "ext", "top10", "uniqueValues" }, GetRules(saved));

        ws.ConditionalFormats.Remove(cf => cf.ConditionalFormatType == XLConditionalFormatType.CellIs);
        using var second = new MemoryStream();
        wb.SaveAs(second, validate: true);
        Assert.AreEqual(new[] { "ext", "top10", "uniqueValues" }, GetRules(second));
    }

    [Test]
    [Issue("201")]
    public void Save_keeps_a_rule_of_the_extension_list_with_the_areas_of_a_data_bar()
    {
        using var original = CreateFile([1, 3], 2);
        using (var package = SpreadsheetDocument.Open(original, true))
        {
            var worksheet = package.WorkbookPart!.WorksheetParts.Single().Worksheet!;
            var lastRule = worksheet.Descendants<ConditionalFormattingRule>().Single(rule => rule.Priority!.Value == 3);
            lastRule.RemoveAllChildren();
            lastRule.Type = ConditionalFormatValues.DataBar;
            lastRule.Rank = null;
            lastRule.FormatId = null;
            lastRule.Append(
                new DataBar(
                    new ConditionalFormatValueObject { Type = ConditionalFormatValueObjectValues.Min },
                    new ConditionalFormatValueObject { Type = ConditionalFormatValueObjectValues.Max },
                    new Color { Rgb = "FF638EC6" }),
                new ConditionalFormattingRuleExtensionList(
                    new ConditionalFormattingRuleExtension(new X14.Id(DataBarId)) { Uri = "{B025F937-C7B1-47D3-B67F-A62EFF666E3E}" }));

            // The extension of the data bar belongs to the rule of the sheet, so its priority has no effect.
            var extensionRule = worksheet.Descendants<X14.ConditionalFormattingRule>().Single();
            extensionRule.InsertBeforeSelf(new X14.ConditionalFormattingRule(
                new X14.DataBar(
                    new X14.ConditionalFormattingValueObject { Type = X14.ConditionalFormattingValueObjectTypeValues.AutoMin },
                    new X14.ConditionalFormattingValueObject { Type = X14.ConditionalFormattingValueObjectTypeValues.AutoMax },
                    new X14.BarAxisColor { Rgb = "FF000000" }))
            {
                Type = ConditionalFormatValues.DataBar,
                Priority = 1,
                Id = DataBarId,
            });
            worksheet.Save();
        }

        using var wb = new XLWorkbook(original);
        using var saved = new MemoryStream();
        wb.SaveAs(saved, validate: true);
        Assert.AreEqual(new[] { "cellIs", "ext", "dataBar" }, GetRules(saved));

        using var second = new MemoryStream();
        wb.SaveAs(second, validate: true);
        Assert.AreEqual(new[] { "cellIs", "ext", "dataBar" }, GetRules(second));

        using var savedPackage = SpreadsheetDocument.Open(second, false);
        var extensions = savedPackage.WorkbookPart!.WorksheetParts.Single().Worksheet!.Descendants<X14.ConditionalFormatting>();
        Assert.AreEqual(new[] { 1, 1 }, extensions.Select(extension => extension.Elements<X14.ConditionalFormattingRule>().Count()));
    }

    // The rules 1 and 3 of the sheet are equal. The extension list has the rule 2.
    [TestCase("A2", new[] { "A1:A1", "ext", "A2:A2" })]
    [TestCase("C1:C5 A1:B9", new[] { "A1:A1", "ext", "A2:A2" })]
    [TestCase("C1:C5 D1", new[] { "A1:A2", "ext" })]
    [TestCase("not-valid", new[] { "A1:A1", "ext", "A2:A2" })]
    [Issue("202")]
    public void Consolidation_does_not_join_rules_over_a_rule_of_the_extension_list(string extensionAreas, string[] expected)
    {
        using var original = CreateFile([1, 3], 2);
        using (var package = SpreadsheetDocument.Open(original, true))
        {
            var worksheet = package.WorkbookPart!.WorksheetParts.Single().Worksheet!;
            var formatting = worksheet.Elements<ConditionalFormatting>().Single();
            var secondFormatting = (ConditionalFormatting)formatting.CloneNode(true);
            formatting.InsertAfterSelf(secondFormatting);
            formatting.SequenceOfReferences = new ListValue<StringValue> { InnerText = "A1" };
            formatting.Elements<ConditionalFormattingRule>().Last().Remove();
            secondFormatting.SequenceOfReferences = new ListValue<StringValue> { InnerText = "A2" };
            secondFormatting.Elements<ConditionalFormattingRule>().Last().Remove();
            secondFormatting.Elements<ConditionalFormattingRule>().Single().Priority = 3;
            worksheet.Descendants<OfficeExcel.ReferenceSequence>().Single().Text = extensionAreas;
            worksheet.Save();
        }

        using var wb = new XLWorkbook(original);
        using var saved = new MemoryStream();
        wb.SaveAs(saved, new SaveOptions { ConsolidateConditionalFormatRanges = true });

        using var savedPackage = SpreadsheetDocument.Open(saved, false);
        var savedWorksheet = savedPackage.WorkbookPart!.WorksheetParts.Single().Worksheet!;
        var rules = savedWorksheet.Descendants<ConditionalFormattingRule>()
            .Select(rule => (Name: ((ConditionalFormatting)rule.Parent!).SequenceOfReferences!.InnerText!, Priority: rule.Priority!.Value))
            .Append((Name: "ext", Priority: savedWorksheet.Descendants<X14.ConditionalFormattingRule>().Single().Priority!.Value));
        Assert.AreEqual(expected, rules.OrderBy(rule => rule.Priority).Select(rule => rule.Name));
    }

    /// <summary>
    /// Create a file with the rules <c>cellIs</c> and <c>top10</c> in the sheet and an <c>expression</c> rule in the
    /// extension list. All rules have the same areas.
    /// </summary>
    private static MemoryStream CreateFile(int[] sheetPriorities, int extensionPriority)
    {
        var ms = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var range = wb.AddWorksheet().Range("A1:A10");
            range.AddConditionalFormat().WhenGreaterThan(5).Fill.SetBackgroundColor(XLColor.Green);
            if (sheetPriorities.Length > 1)
                range.AddConditionalFormat().WhenIsTop(3).Fill.SetBackgroundColor(XLColor.Red);

            wb.SaveAs(ms);
        }

        using var package = SpreadsheetDocument.Open(ms, true);
        var worksheet = package.WorkbookPart!.WorksheetParts.Single().Worksheet!;
        foreach (var (rule, priority) in worksheet.Descendants<ConditionalFormattingRule>().Zip(sheetPriorities))
            rule.Priority = priority;

        var extensionRule = new X14.ConditionalFormattingRule(new OfficeExcel.Formula("Sheet1!A1=1"))
        {
            Type = ConditionalFormatValues.Expression,
            Priority = extensionPriority,
            Id = "{AAAAAAAA-2222-3333-4444-555555555555}",
        };
        var extension = new WorksheetExtension(new X14.ConditionalFormattings(
            new X14.ConditionalFormatting(extensionRule, new OfficeExcel.ReferenceSequence("A1:A10"))))
        {
            Uri = "{78C0D931-6437-407d-A8EE-F0AAD7539E65}",
        };
        worksheet.Append(new WorksheetExtensionList(extension));
        worksheet.Save();
        return ms;
    }

    /// <summary>
    /// Get the types of the rules in the order of the priority. A rule of the extension list has the name <c>ext</c>.
    /// </summary>
    private static List<string> GetRules(MemoryStream stream)
    {
        using var package = SpreadsheetDocument.Open(stream, false);
        var worksheet = package.WorkbookPart!.WorksheetParts.Single().Worksheet!;
        var rules = worksheet.Descendants<ConditionalFormattingRule>()
            .Select(rule => (Name: rule.Type!.InnerText!, Priority: rule.Priority!.Value))
            .Concat(worksheet.Descendants<X14.ConditionalFormattingRule>()
                .Where(rule => rule.Priority is not null)
                .Select(rule => (Name: "ext", Priority: rule.Priority!.Value)))
            .OrderBy(rule => rule.Priority)
            .ToList();
        Assert.AreEqual(Enumerable.Range(1, rules.Count), rules.Select(rule => rule.Priority));
        return rules.Select(rule => rule.Name).ToList();
    }
}
