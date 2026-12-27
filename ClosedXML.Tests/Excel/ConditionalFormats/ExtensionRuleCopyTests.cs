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
/// Excel puts a conditional format in the extension list of the sheet, if the format refers to a different sheet. A copy of the
/// cells to a different sheet also has the format.
/// </summary>
[TestFixture]
[Issue("433")]
public class ExtensionRuleCopyTests
{
    private const string FirstId = "{AAAAAAAA-2222-3333-4444-555555555555}";
    private const string SecondId = "{BBBBBBBB-2222-3333-4444-555555555555}";

    private const string Expression = "<x14:cfRule type=\"expression\" priority=\"2\" id=\"" + FirstId + "\"><xm:f>A1=Source!$A$1</xm:f>" +
                                      "<x14:dxf><font><b/></font></x14:dxf></x14:cfRule>";

    private const string ColorScale = "<x14:cfRule type=\"colorScale\" priority=\"2\" id=\"" + FirstId + "\"><x14:colorScale>" +
                                      "<x14:cfvo type=\"num\"><xm:f>Source!$A$1</xm:f></x14:cfvo><x14:cfvo type=\"max\"/>" +
                                      "<x14:color rgb=\"FFFF0000\"/><x14:color rgb=\"FF00FF00\"/></x14:colorScale></x14:cfRule>";

    private const string DataBar = "<x14:cfRule type=\"dataBar\" priority=\"2\" id=\"" + FirstId + "\"><x14:dataBar>" +
                                   "<x14:cfvo type=\"num\"><xm:f>Source!$A$1</xm:f></x14:cfvo><x14:cfvo type=\"max\"/>" +
                                   "<x14:fillColor rgb=\"FFFF0000\"/></x14:dataBar></x14:cfRule>";

    private const string IconSet = "<x14:cfRule type=\"iconSet\" priority=\"2\" id=\"" + FirstId + "\"><x14:iconSet iconSet=\"3Stars\">" +
                                   "<x14:cfvo type=\"percent\"><xm:f>0</xm:f></x14:cfvo><x14:cfvo type=\"num\"><xm:f>Source!$A$1</xm:f></x14:cfvo>" +
                                   "<x14:cfvo type=\"percent\"><xm:f>67</xm:f></x14:cfvo></x14:iconSet></x14:cfRule>";

    [TestCase(Expression)]
    [TestCase(ColorScale)]
    [TestCase(DataBar)]
    [TestCase(IconSet)]
    public void Copy_of_a_sheet_has_the_rule(string rule)
    {
        using var file = CreateFile(("Rules", CreateFormatting(rule)));
        using var wb = new XLWorkbook(file);
        wb.Worksheet("Rules").CopyTo("Copy");
        using var saved = Save(wb);
        Assert.IsNotEmpty(GetRules(saved, "Copy"));
        Assert.AreEqual(GetRules(saved, "Rules"), GetRules(saved, "Copy"));
        Assert.AreEqual(GetXmlWithoutId(saved, "Rules"), GetXmlWithoutId(saved, "Copy"));
    }

    [Test]
    public void Copy_of_a_sheet_in_a_different_workbook_has_the_rule()
    {
        using var file = CreateFile(("Rules", CreateFormatting(Expression)));
        using var wb = new XLWorkbook(file);
        using var target = new XLWorkbook();
        target.AddWorksheet("Source");
        wb.Worksheet("Rules").CopyTo(target, "Copy");
        using var saved = Save(target);
        Assert.AreEqual("A1:B9 A1=Source!$A$1", GetRules(saved, "Copy"));
    }

    [Test]
    public void Copy_of_a_sheet_keeps_the_order_of_the_rules()
    {
        using var file = CreateFile(("Rules", CreateFormatting(Expression)));
        using var wb = new XLWorkbook(file);
        wb.Worksheet("Rules").Column(4).InsertColumnsBefore(1);
        wb.Worksheet("Rules").CopyTo("Copy");
        using var first = Save(wb);
        Assert.AreEqual("sheet 1, extension 2, sheet 3", GetPriorities(first, "Copy"));

        // The save changes the priorities, and the next copy uses the new ones.
        wb.Worksheet("Copy").ConditionalFormats.Remove(cf => cf.Values[1].Value == "1");
        using var second = Save(wb);
        wb.Worksheet("Copy").CopyTo("Second copy");
        using var third = Save(wb);
        Assert.AreEqual("extension 1, sheet 2", GetPriorities(third, "Second copy"));
    }

    [TestCaseSource(nameof(GetCopies))]
    public void Copy_of_cells_has_the_rule_after_the_rules_of_the_sheet(Action<IXLWorksheet, IXLWorksheet> copy, string expected)
    {
        using var file = CreateFile(("Rules", CreateFormatting(Expression)), ("Target", string.Empty));
        using var wb = new XLWorkbook(file);
        copy(wb.Worksheet("Rules"), wb.Worksheet("Target"));
        using var saved = Save(wb);
        Assert.AreEqual(expected, GetRules(saved, "Target"));
        Assert.AreEqual("A1:B9 A1=Source!$A$1", GetRules(saved, "Rules"));
        Assert.That(GetPriorities(saved, "Target"), Does.Match("extension [0-9]$"));

        // After the save, the rules of the copy follow the changes of the workbook as the other rules do.
        wb.Worksheet("Source").Name = "New";
        using var changed = Save(wb);
        Assert.AreEqual(expected.Replace("Source", "New"), GetRules(changed, "Target"));
    }

    private static IEnumerable<TestCaseData<Action<IXLWorksheet, IXLWorksheet>, string>> GetCopies()
    {
        yield return new((rules, target) => rules.Range("A2:C3").CopyTo(target.Cell("D5")), "D5:E6 D5=Source!$A$1");
        yield return new((rules, target) => rules.Row(2).CopyTo(target.Row(5)), "A5:B5 A5=Source!$A$1");
        yield return new((rules, target) => rules.Column(2).CopyTo(target.Column(4)), "D1:D9 D1=Source!$A$1");
        yield return new((rules, target) => rules.Cell("B9").CopyTo(target.Cell("D5")), "D5:D5 D5=Source!$A$1");

        // The copies of the cells are one rule.
        yield return new((rules, target) =>
        {
            foreach (var cell in rules.Range("A1:B2").Cells())
                cell.CopyTo(target.Cell(cell.Address.RowNumber + 4, cell.Address.ColumnNumber + 3));
        }, "D5:E6 D5=Source!$A$1");

        // The target can copy and move the rule before the save.
        yield return new((rules, target) =>
        {
            rules.Range("A1:A2").CopyTo(target.Cell("D5"));
            target.Range("D5:D6").CopyTo(target.Cell("E5"));
            target.Row(1).InsertRowsAbove(1);
        }, "D6:E7 D6=Source!$A$1");
    }

    [TestCaseSource(nameof(GetCopiesOfTwoRules))]
    public void Copy_of_cells_keeps_the_order_of_two_rules(Action<IXLWorksheet, IXLWorksheet> copy, string expected)
    {
        // The priority gives the order of the rules. The position in the file does not.
        var firstRule = Expression.Replace(FirstId, SecondId).Replace("priority=\"2\"", "priority=\"1\"").Replace("A1=Source", "A1>Source");
        using var file = CreateFile(("Rules", CreateFormatting(Expression) + CreateFormatting(firstRule)), ("Target", string.Empty));
        using var wb = new XLWorkbook(file);
        copy(wb.Worksheet("Rules"), wb.Worksheet("Target"));
        using var saved = Save(wb);
        Assert.AreEqual(expected, GetRules(saved, "Target"));
        Assert.AreEqual("A1:B9 A1>Source!$A$1 | A1:B9 A1=Source!$A$1", GetRules(saved, "Rules"));
    }

    private static IEnumerable<TestCaseData<Action<IXLWorksheet, IXLWorksheet>, string>> GetCopiesOfTwoRules()
    {
        yield return new((rules, target) => rules.Range("A1:B2").CopyTo(target.Cell("A5")), "A5:B6 A5>Source!$A$1 | A5:B6 A5=Source!$A$1");
        yield return new((rules, target) => rules.Cell("A1").CopyTo(target.Cell("A5")), "A5:A5 A5>Source!$A$1 | A5:A5 A5=Source!$A$1");
    }

    [Test]
    public void Copied_cell_has_its_rule_after_the_rules_of_a_copied_sheet()
    {
        var otherRule = CreateFormatting(Expression.Replace("A1=Source!$A$1", "Source!$B$1=1"));
        using var file = CreateFile(("Rules", CreateFormatting(Expression.Replace("priority=\"2\"", "priority=\"4\""))), ("Other", otherRule));
        using var wb = new XLWorkbook(file);

        // Both copies are new in the first save.
        var copy = wb.Worksheet("Rules").CopyTo("Copy");
        wb.Worksheet("Other").Cell("A1").CopyTo(copy.Cell("A1"));
        copy.CopyTo("Second copy");
        using var saved = Save(wb);
        const string expected = "A1:B9 A1=Source!$A$1 | A1:A1 Source!$B$1=1";
        Assert.AreEqual(expected, GetRules(saved, "Copy"));
        Assert.AreEqual(expected, GetRules(saved, "Second copy"));
    }

    [Test]
    public void Copy_does_not_change_a_rule_of_the_target_with_the_same_id()
    {
        // Excel gives a rule of a copied sheet the id of the original rule.
        var otherRule = CreateFormatting(Expression.Replace("A1=Source!$A$1", "Source!$B$1=1")).Replace("A1:B9", "D1:D9");
        using var file = CreateFile(("Rules", CreateFormatting(Expression)), ("Target", otherRule));
        using var wb = new XLWorkbook(file);
        wb.Worksheet("Rules").Range("A1:B2").CopyTo(wb.Worksheet("Target").Cell("A1"));
        using var saved = Save(wb);
        Assert.AreEqual("D1:D9 Source!$B$1=1 | A1:B2 A1=Source!$A$1", GetRules(saved, "Target"));
    }

    [Test]
    public void Removed_copy_is_not_in_the_file()
    {
        using var file = CreateFile(("Rules", CreateFormatting(Expression)), ("Target", string.Empty));
        using var wb = new XLWorkbook(file);
        wb.Worksheet("Rules").Range("A1:B2").CopyTo(wb.Worksheet("Target").Cell("A1"));
        using var first = Save(wb);
        wb.Worksheet("Target").Range("A1:B2").Clear();
        using var second = Save(wb);
        Assert.IsEmpty(GetRules(second, "Target"));
        Assert.IsNotEmpty(GetRules(second, "Rules"));
    }

    [Test]
    public void Copy_of_a_sheet_uses_the_names_of_the_copied_tables()
    {
        using var file = CreateFile(("Rules", CreateFormatting(Expression.Replace("A1=Source!$A$1", "SUM(T[a])=Source!$A$1"))));
        using var wb = new XLWorkbook(file);
        wb.Worksheet("Rules").Cell("E10").InsertTable(new[] { new { a = 1 } }, "T");
        var copy = wb.Worksheet("Rules").CopyTo("Copy");
        using var saved = new MemoryStream();
        wb.SaveAs(saved);
        Assert.AreEqual($"A1:B9 SUM({copy.Tables.Single().Name}[a])=Source!$A$1", GetRules(saved, "Copy"));
    }

    private static string CreateFormatting(string rule)
    {
        return $"<x14:conditionalFormatting xmlns:xm=\"http://schemas.microsoft.com/office/excel/2006/main\">{rule}<xm:sqref>A1:B9</xm:sqref></x14:conditionalFormatting>";
    }

    /// <summary>
    /// Create a file with the sheet <c>Source</c> and other sheets. Each other sheet has the rules in its extension list, and it has
    /// one rule of the sheet before and one after them.
    /// </summary>
    private static MemoryStream CreateFile(params (string Name, string Formattings)[] sheets)
    {
        var ms = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            wb.AddWorksheet("Source");
            foreach (var (name, _) in sheets)
            {
                var ws = wb.AddWorksheet(name);
                ws.Range("J1:J9").AddConditionalFormat().WhenEquals(1).Font.SetBold();
                ws.Range("J1:J9").AddConditionalFormat().WhenEquals(2).Font.SetItalic();
            }

            wb.SaveAs(ms);
        }

        using var package = SpreadsheetDocument.Open(ms, true);
        foreach (var (name, formattings) in sheets.Where(sheet => sheet.Formattings.Length > 0))
        {
            var worksheet = GetWorksheet(package, name);
            worksheet.Descendants<ConditionalFormattingRule>().Single(rule => rule.Priority!.Value == 2).Priority = 3;
            worksheet.Append(new WorksheetExtensionList(
                "<extLst xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">" +
                "<ext uri=\"{78C0D931-6437-407d-A8EE-F0AAD7539E65}\" xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\">" +
                $"<x14:conditionalFormattings>{formattings}</x14:conditionalFormattings></ext></extLst>"));
            worksheet.Save();
        }

        return ms;
    }

    private static MemoryStream Save(XLWorkbook wb)
    {
        var stream = new MemoryStream();
        wb.SaveAs(stream, validate: true);
        return stream;
    }

    /// <summary>
    /// Get the areas and the formulas of the rules in the extension list. Each rule must have its own id.
    /// </summary>
    private static string GetRules(MemoryStream stream, string sheetName)
    {
        using var package = SpreadsheetDocument.Open(stream, false);
        var rules = GetWorksheet(package, sheetName).Descendants<X14.ConditionalFormattingRule>().OrderBy(rule => rule.Priority!.Value).ToList();
        Assert.That(rules.Select(rule => rule.Id?.Value), Is.Unique);
        return string.Join(" | ", rules.Select(rule =>
            $"{rule.Parent!.GetFirstChild<OfficeExcel.ReferenceSequence>()!.Text} {string.Join(",", rule.Descendants<OfficeExcel.Formula>().Select(formula => formula.Text))}"));
    }

    private static string GetXmlWithoutId(MemoryStream stream, string sheetName)
    {
        using var package = SpreadsheetDocument.Open(stream, false);
        var rule = GetWorksheet(package, sheetName).Descendants<X14.ConditionalFormattingRule>().Single();
        rule.Id = null;
        return rule.InnerXml + rule.Priority!.Value;
    }

    private static string GetPriorities(MemoryStream stream, string sheetName)
    {
        using var package = SpreadsheetDocument.Open(stream, false);
        var worksheet = GetWorksheet(package, sheetName);
        var rules = worksheet.Descendants<ConditionalFormattingRule>().Select(rule => (Kind: "sheet", Priority: rule.Priority!.Value))
            .Concat(worksheet.Descendants<X14.ConditionalFormattingRule>().Select(rule => (Kind: "extension", Priority: rule.Priority!.Value)))
            .OrderBy(rule => rule.Priority);
        return string.Join(", ", rules.Select(rule => $"{rule.Kind} {rule.Priority}"));
    }

    private static Worksheet GetWorksheet(SpreadsheetDocument package, string sheetName)
    {
        var workbookPart = package.WorkbookPart!;
        var sheet = workbookPart.Workbook!.Descendants<Sheet>().Single(x => x.Name == sheetName);
        return ((WorksheetPart)workbookPart.GetPartById(sheet.Id!)).Worksheet!;
    }
}
