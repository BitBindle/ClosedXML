using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using ClosedXML.Excel;
using ClosedXML.Tests.Utils;
using DocumentFormat.OpenXml;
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
        Assert.That(GetPriorities(saved, "Target"), Does.Match("^sheet 1, sheet 2, .*extension [0-9]"));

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
    public void Copy_of_cells_keeps_the_order_of_all_rules([Values("Rules", "Target")] string targetName, [Values(1, 2, 9)] int rowCount)
    {
        // The first two rules start in different rows. The rules of the sheet have the priorities 1 and 3.
        var rules = GetRule("Source!$A$1=2", "J2:J9", 2, FirstId) + GetRule("Source!$A$1=4", "J1:J9", 4, SecondId);
        using var file = CreateFile(("Rules", rules), ("Target", string.Empty));
        using var wb = new XLWorkbook(file);
        var source = wb.Worksheet("Rules");
        for (var row = 1; row <= 9; row += rowCount)
            source.Range(row, 10, Math.Min(row + rowCount - 1, 9), 11).CopyTo(wb.Worksheet(targetName).Cell(row, 4));

        using var saved = Save(wb);
        for (var row = 1; row <= 9; ++row)
        {
            Assert.AreEqual(row == 1 ? "1, 2, Source!$A$1=4" : "1, Source!$A$1=2, 2, Source!$A$1=4", GetRulesOfCell(saved, "Rules", $"J{row}"));
            Assert.AreEqual(GetRulesOfCell(saved, "Rules", $"J{row}"), GetRulesOfCell(saved, targetName, $"D{row}"));
        }
    }

    [Test]
    public void Copy_of_single_cells_keeps_the_order_of_all_rules()
    {
        var rules = GetRule("Source!$A$1=2", "J2:J9", 2, FirstId) + GetRule("Source!$A$1=4", "J1:J9", 4, SecondId);
        using var file = CreateFile(("Rules", rules), ("Target", string.Empty));
        using var wb = new XLWorkbook(file);
        for (var row = 1; row <= 9; ++row)
            wb.Worksheet("Rules").Cell(row, 10).CopyTo(wb.Worksheet("Target").Cell(row, 4));

        using var saved = Save(wb);
        for (var row = 1; row <= 9; ++row)
            Assert.AreEqual(GetRulesOfCell(saved, "Rules", $"J{row}"), GetRulesOfCell(saved, "Target", $"D{row}"));
    }

    [Test]
    public void Copied_rules_are_after_the_rules_of_the_target()
    {
        var rule = GetRule("Source!$A$1=1", "J1:J9", 2, FirstId);
        using var file = CreateFile(("Rules", rule), ("Target", string.Empty));
        using var wb = new XLWorkbook(file);
        var target = wb.Worksheet("Target");

        // A copy of a single cell keeps the rules of the target.
        wb.Worksheet("Rules").Cell("J1").CopyTo(target.Cell("J1"));
        target.Cell("J1").AddConditionalFormat().WhenEquals(3).Font.SetBold();
        wb.Worksheet("Rules").Cell("J1").CopyTo(target.Cell("J1"));
        using var saved = Save(wb);
        const string copy = "1, Source!$A$1=1, 2";
        Assert.AreEqual($"1, 2, {copy}, 3, {copy}", GetRulesOfCell(saved, "Target", "J1"));
    }

    [Test]
    public void Many_copies_of_a_row_keep_the_order_of_all_rules()
    {
        // No copy can join a rule, because the rule of the sheet for the same cell is always between two extension rules. The test
        // needs minutes if each copy compares all pairs of rules.
        const int rowCount = 2000;
        using var file = CreateFile(("Rules", GetRule("Source!$A$1=1", "J1:J9", 2, FirstId)), ("Target", string.Empty));
        using var wb = new XLWorkbook(file);
        var target = wb.Worksheet("Target");
        target.ConditionalFormats.RemoveAll();
        for (var row = 1; row <= rowCount; ++row)
            wb.Worksheet("Rules").Row(1).CopyTo(target.Row(row));

        using var saved = Save(wb);
        Assert.AreEqual("1, Source!$A$1=1, 2", GetRulesOfCell(saved, "Target", "J1"));
        Assert.AreEqual("1, Source!$A$1=1, 2", GetRulesOfCell(saved, "Target", $"J{rowCount}"));
    }

    [Test]
    public void Many_copies_of_a_rule_are_one_rule([Values(1, 2)] int distance)
    {
        // The consolidation of all areas for each copy needs minutes.
        const int copyCount = 2000;
        using var file = CreateFile(("Rules", CreateFormatting(Expression)), ("Target", string.Empty));
        using var wb = new XLWorkbook(file);
        for (var i = 0; i < copyCount; ++i)
            wb.Worksheet("Rules").Range("A1:B1").CopyTo(wb.Worksheet("Target").Cell(1 + i * distance, 1));

        using var saved = Save(wb);
        var rows = Enumerable.Range(0, copyCount).Select(i => 1 + i * distance);
        var expected = distance == 1 ? $"A1:B{copyCount}" : string.Join(" ", rows.Select(row => $"A{row}:B{row}"));
        Assert.AreEqual(expected + " A1=Source!$A$1", GetRules(saved, "Target"));
    }

    [Test]
    public void Many_copies_of_a_cell_are_one_rule()
    {
        // The second copy of a row joins the first one. The other rows stay separate.
        const int rowCount = 1000;
        using var file = CreateFile(("Rules", CreateFormatting(Expression)), ("Target", string.Empty));
        using var wb = new XLWorkbook(file);
        var source = wb.Worksheet("Rules").Cell("A1");
        for (var i = 0; i < rowCount; ++i)
        {
            source.CopyTo(wb.Worksheet("Target").Cell(1 + 2 * i, 1));
            source.CopyTo(wb.Worksheet("Target").Cell(1 + 2 * i, 2));
        }

        using var saved = Save(wb);
        var areas = string.Join(" ", Enumerable.Range(0, rowCount).Select(i => $"A{1 + 2 * i}:B{1 + 2 * i}"));
        Assert.AreEqual(areas + " A1=Source!$A$1", GetRules(saved, "Target"));
    }

    [Test]
    public void Copied_rule_without_a_priority_gets_one()
    {
        using var file = CreateFile(("Rules", CreateFormatting(Expression)), ("Target", string.Empty));
        using (var package = SpreadsheetDocument.Open(file, true))
        {
            var worksheet = GetWorksheet(package, "Rules");
            worksheet.Descendants<X14.ConditionalFormattingRule>().Single().Priority = null;
            worksheet.Save();
        }

        using var wb = new XLWorkbook(file);
        wb.Worksheet("Rules").Range("A1:B2").CopyTo(wb.Worksheet("Target").Cell("A1"));
        using var saved = Save(wb);
        using var result = SpreadsheetDocument.Open(saved, false);
        Assert.AreEqual(3, GetWorksheet(result, "Target").Descendants<X14.ConditionalFormattingRule>().Single().Priority?.Value);
    }

    [Test]
    public void Failed_save_does_not_change_the_copies_of_the_next_save()
    {
        using var file = CreateFile(("Rules", GetRule("Source!$A$1=1", "J1:J9", 2, FirstId)), ("Target", string.Empty));
        using (var package = SpreadsheetDocument.Open(file, true))
        {
            // The attribute makes the validation fail. The save creates all parts before the validation.
            var fileVersion = new FileVersion();
            fileVersion.SetAttribute(new OpenXmlAttribute("wrong", string.Empty, "1"));
            package.WorkbookPart!.Workbook!.InsertAt(fileVersion, 0);
            package.WorkbookPart.Workbook.Save();
        }

        using var wb = new XLWorkbook(file);
        wb.Worksheet("Rules").Cell("J1").CopyTo(wb.Worksheet("Target").Cell("J1"));
        Assert.Throws<ApplicationException>(() => wb.SaveAs(new MemoryStream(), validate: true));

        using var saved = new MemoryStream();
        wb.SaveAs(saved);
        Assert.AreEqual("1, 2, 1, Source!$A$1=1, 2", GetRulesOfCell(saved, "Target", "J1"));
    }

    [Test]
    public void Save_after_a_delete_of_the_file_has_the_rules()
    {
        using var temporaryFile = new TemporaryFile();
        using (var file = CreateFile(("Rules", CreateFormatting(Expression)), ("Target", string.Empty)))
            File.WriteAllBytes(temporaryFile.Path, file.ToArray());

        using var wb = new XLWorkbook(temporaryFile.Path);
        File.Delete(temporaryFile.Path);
        for (var i = 0; i < 2; ++i)
        {
            wb.SaveAs(temporaryFile.Path);
            using var saved = new MemoryStream(File.ReadAllBytes(temporaryFile.Path));
            Assert.AreEqual("A1:B9 A1=Source!$A$1", GetRules(saved, "Rules"));
        }
    }

    [Test]
    public void Copied_rules_are_after_a_rule_without_a_priority([Values(null, int.MaxValue)] int? priority)
    {
        using var file = CreateFile(("Rules", GetRule("Source!$A$1=1", "J1:J9", 2, FirstId)), ("Target", string.Empty));
        using (var package = SpreadsheetDocument.Open(file, true))
        {
            var worksheet = GetWorksheet(package, "Target");
            var rule = worksheet.Descendants<ConditionalFormattingRule>().Single(rule => rule.Priority!.Value == 2);
            rule.Priority = priority;
            worksheet.Save();
        }

        using var wb = new XLWorkbook(file);
        wb.Worksheet("Rules").Cell("J1").CopyTo(wb.Worksheet("Target").Cell("J1"));
        using var saved = Save(wb);
        Assert.AreEqual("1, 2, 1, Source!$A$1=1, 2", GetRulesOfCell(saved, "Target", "J1"));
    }

    [Test]
    public void Copied_rules_are_after_an_extension_rule_with_the_highest_priority()
    {
        var otherRule = GetRule("Source!$A$1=2", "J1:J9", int.MaxValue, SecondId);
        using var file = CreateFile(("Rules", GetRule("Source!$A$1=1", "J1:J9", 2, FirstId)), ("Target", otherRule));
        using var wb = new XLWorkbook(file);
        wb.Worksheet("Rules").Cell("J1").CopyTo(wb.Worksheet("Target").Cell("J1"));
        using var saved = Save(wb);
        Assert.AreEqual("1, 2, Source!$A$1=2, 1, Source!$A$1=1, 2", GetRulesOfCell(saved, "Target", "J1"));
    }

    [Test]
    public void Copied_rule_of_the_sheet_is_after_a_rule_of_a_pivot_table()
    {
        var otherRule = GetRule("Source!$A$1=2", "J1:J9", 4, SecondId).Replace("<x14:conditionalFormatting ", "<x14:conditionalFormatting pivot=\"1\" ");
        using var file = CreateFile(("Rules", string.Empty), ("Target", otherRule));
        using var wb = new XLWorkbook(file);
        wb.Worksheet("Rules").Cell("J1").CopyTo(wb.Worksheet("Target").Cell("J1"));
        using var saved = Save(wb);
        Assert.AreEqual("1, 2, Source!$A$1=2, 1, 2", GetRulesOfCell(saved, "Target", "J1"));
    }

    [Test]
    public void Copied_rules_are_after_the_other_rules_of_the_file([Values] bool isOfPivotTable)
    {
        // The collection of the sheet does not have a rule of a pivot table or a rule without an id.
        var rule = GetRule("Source!$A$1=1", "J1:J9", 2, FirstId);
        var otherRule = GetRule("Source!$A$1=2", "J1:J9", 4, SecondId);
        otherRule = isOfPivotTable
            ? otherRule.Replace("<x14:conditionalFormatting ", "<x14:conditionalFormatting pivot=\"1\" ")
            : otherRule.Replace($" id=\"{SecondId}\"", string.Empty);
        using var file = CreateFile(("Rules", rule), ("Target", otherRule));
        using var wb = new XLWorkbook(file);
        var target = wb.Worksheet("Target");
        for (var i = 3; i <= 5; ++i)
            target.Cell("J1").AddConditionalFormat().WhenEquals(i).Font.SetBold();

        // The save increases the priority of the other rule.
        Save(wb).Dispose();
        wb.Worksheet("Rules").Cell("J1").CopyTo(target.Cell("J1"));
        using var saved = Save(wb);
        const string copy = "1, Source!$A$1=1, 2";
        Assert.AreEqual("1, 2, 3, 4, 5, Source!$A$1=2, " + copy, GetRulesOfCell(saved, "Target", "J1"));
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

    private static string GetRule(string formula, string areas, int priority, string id)
    {
        var rule = Expression.Replace("A1=Source!$A$1", formula).Replace("priority=\"2\"", $"priority=\"{priority}\"").Replace(FirstId, id);
        return CreateFormatting(rule).Replace("A1:B9", areas);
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

    /// <summary>
    /// Get the formulas of the rules for a cell in the order of the priorities.
    /// </summary>
    private static string GetRulesOfCell(MemoryStream stream, string sheetName, string cell)
    {
        using var package = SpreadsheetDocument.Open(stream, false);
        var worksheet = GetWorksheet(package, sheetName);
        var rules = worksheet.Descendants<ConditionalFormattingRule>()
            .Select(rule => (Priority: rule.Priority!.Value, Areas: ((ConditionalFormatting)rule.Parent!).SequenceOfReferences!.InnerText, Formula: rule.GetFirstChild<Formula>()!.Text))
            .Concat(worksheet.Descendants<X14.ConditionalFormattingRule>()
                .Select(rule => (Priority: rule.Priority!.Value, Areas: rule.Parent!.GetFirstChild<OfficeExcel.ReferenceSequence>()!.Text, Formula: rule.GetFirstChild<OfficeExcel.Formula>()!.Text)))
            .ToList();
        Assert.That(rules.Select(rule => rule.Priority), Is.Unique);
        var point = Point.Parse(cell);
        return string.Join(", ", rules
            .Where(rule => rule.Areas.Split(' ').Any(area => Area.Parse(area).Contains(point)))
            .OrderBy(rule => rule.Priority)
            .Select(rule => rule.Formula));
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
