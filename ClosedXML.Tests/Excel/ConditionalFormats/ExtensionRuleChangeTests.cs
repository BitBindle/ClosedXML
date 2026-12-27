using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using ClosedXML.Excel;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using NUnit.Framework;
using OfficeExcel = DocumentFormat.OpenXml.Office.Excel;
using X14 = DocumentFormat.OpenXml.Office2010.Excel;

namespace ClosedXML.Tests.Excel.ConditionalFormats;

/// <summary>
/// Excel puts a conditional format in the extension list of the sheet, if the format refers to a different sheet. A change of the
/// workbook must also change the areas and the formulas of these rules.
/// </summary>
[TestFixture]
[Issue("274")]
public class ExtensionRuleChangeTests
{
    private const string FirstId = "{AAAAAAAA-2222-3333-4444-555555555555}";
    private const string SecondId = "{BBBBBBBB-2222-3333-4444-555555555555}";

    private const string ColorScale = "<x14:cfRule type=\"colorScale\" priority=\"1\" id=\"" + FirstId + "\"><x14:colorScale>" +
                                      "<x14:cfvo type=\"num\"><xm:f>Source!$A$1</xm:f></x14:cfvo><x14:cfvo type=\"max\"/>" +
                                      "<x14:color rgb=\"FFFF0000\"/><x14:color rgb=\"FF00FF00\"/></x14:colorScale></x14:cfRule>";

    private const string DataBar = "<x14:cfRule type=\"dataBar\" priority=\"1\" id=\"" + FirstId + "\"><x14:dataBar>" +
                                   "<x14:cfvo type=\"num\"><xm:f>Source!$A$1</xm:f></x14:cfvo><x14:cfvo type=\"max\"/>" +
                                   "<x14:fillColor rgb=\"FFFF0000\"/></x14:dataBar></x14:cfRule>";

    private const string IconSet = "<x14:cfRule type=\"iconSet\" priority=\"1\" id=\"" + FirstId + "\"><x14:iconSet iconSet=\"3Stars\">" +
                                   "<x14:cfvo type=\"percent\"><xm:f>0</xm:f></x14:cfvo><x14:cfvo type=\"num\"><xm:f>Source!$A$1</xm:f></x14:cfvo>" +
                                   "<x14:cfvo type=\"percent\"><xm:f>67</xm:f></x14:cfvo></x14:iconSet></x14:cfRule>";

    [TestCaseSource(nameof(GetChanges))]
    public void Rule_follows_a_change_of_the_workbook(string areas, string formula, Action<IXLWorksheet, IXLWorksheet> change, string expected)
    {
        using var file = CreateFile(CreateFormatting(CreateExpression(formula), areas));
        using var wb = new XLWorkbook(file);
        change(wb.Worksheet("Rules"), wb.Worksheet("Source"));
        using var saved = new MemoryStream();
        wb.SaveAs(saved, validate: true);
        Assert.AreEqual(expected, GetRules(saved));

        // The second save has the file of the first save as its source. The third save has a loaded file.
        using var second = new MemoryStream();
        wb.SaveAs(second, validate: true);
        Assert.AreEqual(expected, GetRules(second));

        using var loaded = new XLWorkbook(saved);
        using var third = new MemoryStream();
        loaded.SaveAs(third, validate: true);
        Assert.AreEqual(expected, GetRules(third));
    }

    private static IEnumerable<TestCaseData<string, string, Action<IXLWorksheet, IXLWorksheet>, string>> GetChanges()
    {
        // Without a change, the text of the file stays.
        yield return new("A2:A9  C2", "Source!$A1 = 1", (_, _) => { }, "A2:A9  C2 Source!$A1 = 1");

        yield return new("A2:A9", "Source!$A1=1", (_, source) => source.Name = "New name", "A2:A9 'New name'!$A1=1");
        yield return new("A2:A9", "Source!$A1=1", (_, source) => source.Delete(), "A2:A9 #REF!=1");
        yield return new("A2:A9", "Source!$A1=1", (_, source) => source.Column(1).InsertColumnsBefore(2), "A2:A9 Source!$C1=1");
        yield return new("A2:A9", "Source!$B$3=1", (_, source) => source.Row(3).Delete(), "A2:A9 #REF!=1");
        yield return new("A2:A9", "SUM(T[a])=A2", (_, source) => source.Table("T").Name = "Other", "A2:A9 SUM(Other[a])=A2");
        yield return new("A2:A9", "A2=Source!$A$1", (rules, _) => rules.Row(1).InsertRowsAbove(3), "A5:A12 A5=Source!$A$1");
        yield return new("A2:A9", "A2=Source!$A$1", (rules, _) => rules.Rows(1, 12).Delete(), "");

        // The rule splits, because the moved cells need a different formula.
        yield return new("A2:B9", "$C2=Source!$A$1", (rules, _) => rules.Range("A1:A1").InsertRowsAbove(1), "A3:A10 $C2=Source!$A$1 | B2:B9 $C2=Source!$A$1");

        // A clear removes the conditional formats of the cells.
        yield return new("A2:A9", "A2=Source!$A$1", (rules, _) => rules.Range("A1:A5").Clear(), "A6:A9 A6=Source!$A$1");
        yield return new("A2:A9", "A2=Source!$A$1", (rules, _) => rules.Cell("A2").Clear(XLClearOptions.ConditionalFormats), "A3:A9 A3=Source!$A$1");
        yield return new("A2:A9", "A2=Source!$A$1", (rules, _) => rules.Clear(), "");

        // A copy has the rules of its source.
        yield return new("A2:A9", "A2=Source!$A$1", (rules, _) => rules.Row(4).CopyTo(rules.Row(5)), "A2:A9 A2=Source!$A$1");
        yield return new("A2:A9", "A2=Source!$A$1", (rules, _) => rules.Range("A2:A3").CopyTo(rules.Cell("C5")), "A2:A9 C5:C6 A2=Source!$A$1");
        yield return new("A2:A9", "A2=Source!$A$1", (rules, _) => rules.Range("A1:A2").CopyTo(rules.Cell("A3")), "A2:A2 A4:A9 A2=Source!$A$1");
        yield return new("A2", "A2=Source!$A$1", (rules, _) => rules.Range("A1:A2").CopyTo(rules.Cell("A2")), "A3:A3 A3=Source!$A$1");
        yield return new("A2:A9", "A2=Source!$A$1", (rules, _) => rules.Cell("A2").CopyTo("C5"), "A2:A9 C5:C5 A2=Source!$A$1");
        yield return new("A2:A9", "A2=Source!$A$1", (rules, source) => source.Range("A2:A3").CopyTo(rules.Cell("A2")), "A4:A9 A4=Source!$A$1");
        yield return new("A2:A3", "A2=", (rules, _) => rules.Cell("A2").AsRange().CopyTo(rules.Cell("C5")), "A2:A3 A2= | C5:C5 A2=");
    }

    [Test]
    public void Rules_of_a_split_follow_a_change_after_a_save()
    {
        using var file = CreateFile(CreateFormatting(CreateExpression("$C2=Source!$A$1"), "A2:B9"));
        using var wb = new XLWorkbook(file);
        var rules = wb.Worksheet("Rules");
        rules.Range("A1:A1").InsertRowsAbove(1);
        using var first = new MemoryStream();
        wb.SaveAs(first, validate: true);

        rules.Range("A3:A10").Clear();
        rules.Row(1).InsertRowsAbove(1);
        using var second = new MemoryStream();
        wb.SaveAs(second, validate: true);
        Assert.AreEqual("B3:B10 $C3=Source!$A$1", GetRules(second));
    }

    [Test]
    public void Copy_of_a_color_scale_uses_only_the_values_of_the_copied_cells()
    {
        using var file = CreateFile(CreateFormatting(ColorScale, "A1:A9"));
        using var wb = new XLWorkbook(file);
        wb.Worksheet("Rules").Range("A1:A9").CopyTo(wb.Worksheet("Rules").Cell("C1"));
        using var saved = new MemoryStream();
        wb.SaveAs(saved, validate: true);
        Assert.AreEqual("A1:A9 Source!$A$1 | C1:C9 Source!$A$1", GetRules(saved));
    }

    [Test]
    public void Escaped_character_of_a_formula_is_a_part_of_the_name()
    {
        // The text "_x0041_" of the name has the underscore as an escaped character in the file.
        using var file = CreateFile(CreateFormatting(CreateExpression("_x005F_x0041_!$A$1=1"), "A1:A9"), "_x0041_");
        using var wb = new XLWorkbook(file);
        wb.Worksheet("_x0041_").Name = "_x0042_";
        using var saved = new MemoryStream();
        wb.SaveAs(saved, validate: true);
        Assert.AreEqual("A1:A9 _x005F_x0042_!$A$1=1", GetRules(saved));
    }

    [TestCase(ColorScale, "A1:A9 New!$A$1")]
    [TestCase(DataBar, "A1:A9 New!$A$1")]
    [TestCase(IconSet, "A1:A9 0,New!$A$1,67")]
    public void Thresholds_follow_a_change(string rule, string expected)
    {
        using var file = CreateFile(CreateFormatting(rule, "A1:A9"));
        using var wb = new XLWorkbook(file);
        wb.Worksheet("Source").Name = "New";
        using var saved = new MemoryStream();
        wb.SaveAs(saved, validate: true);
        Assert.AreEqual(expected, GetRules(saved));
    }

    [Test]
    public void Rules_with_the_same_areas_can_get_different_areas()
    {
        // The formula of the first rule has no relative reference, so the insert does not split it.
        var rules = CreateExpression("Source!$A$1=1") +
                    CreateExpression("$C1=Source!$A$1", SecondId, 2);
        using var file = CreateFile(CreateFormatting(rules, "A1:B9"));
        using var wb = new XLWorkbook(file);
        wb.Worksheet("Rules").Range("A1:A1").InsertRowsAbove(1);
        using var saved = new MemoryStream();
        wb.SaveAs(saved, validate: true);
        Assert.AreEqual("A2:A10 B1:B9 Source!$A$1=1 | A2:A10 $C1=Source!$A$1 | B1:B9 $C1=Source!$A$1", GetRules(saved));
    }

    [Test]
    public void Only_the_formulas_of_a_pivot_table_format_follow_a_change()
    {
        using var file = CreateFile(CreateFormatting(CreateExpression("Source!$A$1=1"), "A1:A9", " pivot=\"1\""));
        using var wb = new XLWorkbook(file);
        wb.Worksheet("Source").Name = "New";
        wb.Worksheet("New").Row(1).InsertRowsAbove(1);
        wb.Worksheet("Rules").Row(1).InsertRowsAbove(1);
        wb.Worksheet("Rules").Range("A1:B2").Clear();
        using var saved = new MemoryStream();
        wb.SaveAs(saved);
        Assert.AreEqual("A1:A9 New!$A$2=1", GetRules(saved));
    }

    // The save can't find a rule without its own id.
    [TestCase("id=\"" + FirstId + "\"", "A1:A9")]
    [TestCase("", "not-valid")]
    public void Rule_that_can_not_follow_a_change_stays(string deletedText, string areas)
    {
        var rule = CreateExpression("Source!$A$1=1");
        if (deletedText.Length > 0)
            rule = rule.Replace(deletedText, string.Empty);

        using var file = CreateFile(CreateFormatting(rule, areas));
        using var wb = new XLWorkbook(file);
        wb.Worksheet("Source").Name = "New";
        wb.Worksheet("Rules").Row(1).InsertRowsAbove(1);
        using var saved = new MemoryStream();
        wb.SaveAs(saved);
        Assert.AreEqual(areas + " Source!$A$1=1", GetRules(saved));
    }

    [Test]
    public void Rule_is_not_a_conditional_format_of_the_public_api()
    {
        using var file = CreateFile(CreateFormatting(CreateExpression("Source!$A$1=1"), "A1:A9"));
        using var wb = new XLWorkbook(file);
        Assert.IsEmpty(wb.Worksheet("Rules").ConditionalFormats);
    }

    private static string CreateExpression(string formula, string id = FirstId, int priority = 1)
    {
        return $"<x14:cfRule type=\"expression\" priority=\"{priority}\" id=\"{id}\"><xm:f>{formula}</xm:f><x14:dxf><font><b/></font></x14:dxf></x14:cfRule>";
    }

    private static string CreateFormatting(string rules, string areas, string attribute = "")
    {
        return $"<x14:conditionalFormatting xmlns:xm=\"http://schemas.microsoft.com/office/excel/2006/main\"{attribute}>{rules}<xm:sqref>{areas}</xm:sqref></x14:conditionalFormatting>";
    }

    /// <summary>
    /// Create a file with the sheet <c>Rules</c> and the sheet <c>Source</c>. The first sheet has the rules in its extension list.
    /// The second one has the table <c>T</c> with the column <c>a</c>.
    /// </summary>
    private static MemoryStream CreateFile(string formattings, string sourceName = "Source")
    {
        var ms = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            wb.AddWorksheet("Rules");
            wb.AddWorksheet(sourceName).Cell("E10").InsertTable(new[] { new { a = 1 } }, "T");
            wb.SaveAs(ms);
        }

        using var package = SpreadsheetDocument.Open(ms, true);
        var worksheet = GetWorksheet(package);
        worksheet.Append(new WorksheetExtensionList(
            "<extLst xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">" +
            "<ext uri=\"{78C0D931-6437-407d-A8EE-F0AAD7539E65}\" xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\">" +
            $"<x14:conditionalFormattings>{formattings}</x14:conditionalFormattings></ext></extLst>"));
        worksheet.Save();
        return ms;
    }

    /// <summary>
    /// Get the areas and the formulas of the rules in the extension list. Each rule must have its own id.
    /// </summary>
    private static string GetRules(MemoryStream stream)
    {
        using var package = SpreadsheetDocument.Open(stream, false);
        var rules = GetWorksheet(package).Descendants<X14.ConditionalFormattingRule>().OrderBy(rule => rule.Priority!.Value).ToList();
        Assert.That(rules.Select(rule => rule.Id?.Value), Is.Unique);
        Assert.IsTrue(rules.All(rule => rule.Type!.Value != ConditionalFormatValues.Expression || rule.Descendants<Bold>().Any()));
        return string.Join(" | ", rules.Select(rule =>
            $"{rule.Parent!.GetFirstChild<OfficeExcel.ReferenceSequence>()!.Text} {string.Join(",", rule.Descendants<OfficeExcel.Formula>().Select(formula => formula.Text))}"));
    }

    private static Worksheet GetWorksheet(SpreadsheetDocument package)
    {
        var workbookPart = package.WorkbookPart!;
        var sheet = workbookPart.Workbook!.Descendants<Sheet>().Single(x => x.Name == "Rules");
        return ((WorksheetPart)workbookPart.GetPartById(sheet.Id!)).Worksheet!;
    }
}
