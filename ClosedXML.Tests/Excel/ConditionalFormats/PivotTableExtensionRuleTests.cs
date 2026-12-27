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
/// Excel puts a conditional format of a pivot table in the extension list of the sheet, if the format refers to a different sheet.
/// The pivot table has an item with the id of the rule.
/// </summary>
[TestFixture]
[Issue("436")]
public class PivotTableExtensionRuleTests
{
    private const string FirstId = "{AAAAAAAA-2222-3333-4444-555555555555}";
    private const string SecondId = "{BBBBBBBB-2222-3333-4444-555555555555}";

    [TestCaseSource(nameof(GetChanges))]
    public void Rule_moves_with_its_pivot_table(Action<IXLWorksheet, IXLWorksheet> change, string firstRule, string secondRule)
    {
        using var file = CreateFile();
        using var wb = new XLWorkbook(file);
        change(wb.Worksheet("Pivots"), wb.Worksheet("Source"));

        using var saved = new MemoryStream();
        wb.SaveAs(saved);
        Assert.AreEqual(new[] { firstRule, secondRule }.Where(rule => rule.Length > 0), GetRules(saved));
    }

    private static IEnumerable<TestCaseData<Action<IXLWorksheet, IXLWorksheet>, string, string>> GetChanges()
    {
        const string first = "C5:C6 E9:E10 C5>Source!$H$1+$A$1";
        const string second = "K5:K6 K5>Source!$H$1+$A$1";
        yield return new((_, _) => { }, first, second);

        yield return new((pivots, _) => pivots.Row(1).InsertRowsAbove(2), "C7:C8 E11:E12 C7>Source!$H$1+$A$3", "K7:K8 K7>Source!$H$1+$A$3");
        yield return new((pivots, _) => pivots.Row(2).Delete(), "C4:C5 E8:E9 C4>Source!$H$1+$A$1", "K4:K5 K4>Source!$H$1+$A$1");
        yield return new((pivots, _) => pivots.Column(1).InsertColumnsBefore(1), "D5:D6 F9:F10 D5>Source!$H$1+$B$1", "L5:L6 L5>Source!$H$1+$B$1");
        yield return new((pivots, _) => pivots.Column(1).Delete(), "B5:B6 D9:D10 B5>Source!$H$1+#REF!", "J5:J6 J5>Source!$H$1+#REF!");

        // The second pivot table moves alone.
        yield return new((pivots, _) => pivots.Range("I1:M2").InsertRowsAbove(2), first, "K7:K8 K7>Source!$H$1+$A$1");
        yield return new((pivots, _) => pivots.Column(8).InsertColumnsBefore(3), first, "N5:N6 N5>Source!$H$1+$A$1");

        // The areas stay, because the pivot tables stay.
        yield return new((pivots, _) => pivots.Row(30).InsertRowsAbove(1), first, second);
        yield return new((pivots, _) => pivots.Row(5).Clear(), first, second);
        yield return new((_, source) => source.Row(1).InsertRowsAbove(1), "C5:C6 E9:E10 C5>Source!$H$2+$A$1", "K5:K6 K5>Source!$H$2+$A$1");

        // A deleted pivot table has no conditional format.
        yield return new((pivots, _) => pivots.PivotTables.Delete("First"), "", second);
        yield return new((pivots, _) => pivots.PivotTables.DeleteAll(), "", "");
    }

    [Test]
    public void Rule_without_a_pivot_table_does_not_move()
    {
        using var file = CreateFile(withItems: false);
        using var wb = new XLWorkbook(file);
        wb.Worksheet("Pivots").Row(1).InsertRowsAbove(2);
        wb.Worksheet("Pivots").PivotTables.DeleteAll();

        using var saved = new MemoryStream();
        wb.SaveAs(saved);
        Assert.AreEqual(new[] { "C5:C6 E9:E10 C5>Source!$H$1+$A$1", "K5:K6 K5>Source!$H$1+$A$1" }, GetRules(saved));
    }

    /// <summary>
    /// Create a file with two pivot tables in the sheet <c>Pivots</c>. Each one has a rule in the extension list of the sheet.
    /// </summary>
    /// <param name="withItems">Does a pivot table have an item with the id of its rule?</param>
    private static MemoryStream CreateFile(bool withItems = true)
    {
        var ms = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var pivots = wb.AddWorksheet("Pivots");
            var source = wb.AddWorksheet("Source");
            source.Cell("A1").InsertData(new object[] { ("Name", "Value"), ("a", 1), ("b", 2) });
            foreach (var (name, cell) in new[] { ("First", "B4"), ("Second", "J4") })
            {
                var pivotTable = pivots.PivotTables.Add(name, pivots.Cell(cell), source.Range("A1:B3"));
                pivotTable.RowLabels.Add("Name");
                pivotTable.Values.Add("Value");
            }

            wb.SaveAs(ms);
        }

        using var package = SpreadsheetDocument.Open(ms, true);
        var worksheet = GetWorksheet(package);
        const string dxf = "<x14:dxf><font><b/></font></x14:dxf>";
        worksheet.Append(new WorksheetExtensionList(
            "<extLst xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">" +
            "<ext uri=\"{78C0D931-6437-407d-A8EE-F0AAD7539E65}\" xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\">" +
            "<x14:conditionalFormattings xmlns:xm=\"http://schemas.microsoft.com/office/excel/2006/main\">" +
            $"<x14:conditionalFormatting pivot=\"1\"><x14:cfRule type=\"expression\" priority=\"1\" id=\"{FirstId}\"><xm:f>C5&gt;Source!$H$1+$A$1</xm:f>{dxf}</x14:cfRule><xm:sqref>C5:C6 E9:E10</xm:sqref></x14:conditionalFormatting>" +
            $"<x14:conditionalFormatting pivot=\"1\"><x14:cfRule type=\"expression\" priority=\"2\" id=\"{SecondId}\"><xm:f>K5&gt;Source!$H$1+$A$1</xm:f>{dxf}</x14:cfRule><xm:sqref>K5:K6</xm:sqref></x14:conditionalFormatting>" +
            "</x14:conditionalFormattings></ext></extLst>"));
        worksheet.Save();
        if (!withItems)
            return ms;

        foreach (var definition in worksheet.WorksheetPart!.PivotTableParts.Select(part => part.PivotTableDefinition!).ToList())
        {
            // The letter case of an id has no meaning.
            var id = definition.Name!.Value == "First" ? FirstId.ToLowerInvariant() : SecondId;
            var definition2010 = definition.Descendants<X14.PivotTableDefinition>().Single();
            definition2010.InnerXml +=
                "<x14:conditionalFormats xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\" count=\"1\">" +
                $"<x14:conditionalFormat priority=\"1\" id=\"{id}\"><x14:pivotAreas count=\"1\">" +
                "<pivotArea xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" type=\"data\" outline=\"0\" collapsedLevelsAreSubtotals=\"1\" fieldPosition=\"0\"/>" +
                "</x14:pivotAreas></x14:conditionalFormat></x14:conditionalFormats>";
            definition.Save();
        }

        return ms;
    }

    /// <summary>
    /// Get the areas and the formulas of the rules in the extension list.
    /// </summary>
    private static List<string> GetRules(MemoryStream stream)
    {
        using var package = SpreadsheetDocument.Open(stream, false);
        var worksheet = GetWorksheet(package);
        return worksheet.Descendants<X14.ConditionalFormattingRule>()
            .OrderBy(rule => rule.Priority!.Value)
            .Select(rule => $"{rule.Parent!.GetFirstChild<OfficeExcel.ReferenceSequence>()!.Text} {rule.GetFirstChild<OfficeExcel.Formula>()!.Text}")
            .ToList();
    }

    private static Worksheet GetWorksheet(SpreadsheetDocument package)
    {
        var workbookPart = package.WorkbookPart!;
        var sheet = workbookPart.Workbook!.Descendants<Sheet>().Single(x => x.Name == "Pivots");
        return ((WorksheetPart)workbookPart.GetPartById(sheet.Id!)).Worksheet!;
    }
}
