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
    [Issue("444")]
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

        // A change of the target cell is not a change of the other cells. A relative reference keeps its distance.
        yield return new((pivots, _) => SetTargetCell(pivots, "B9"), "C10:C11 E14:E15 C10>Source!$H$1+$A$1", second);
        yield return new((pivots, _) => SetTargetCell(pivots, "D2"), "E3:E4 G7:G8 E3>Source!$H$1+$A$1", second);
        yield return new((pivots, _) => SetTargetCell(pivots, "B4"), first, second);

        // A filter moves the pivot table two rows down.
        yield return new((pivots, _) => AddFilter(pivots), "C7:C8 E11:E12 C7>Source!$H$1+$A$1", second);
        yield return new((pivots, _) =>
        {
            AddFilter(pivots);
            SetTargetCell(pivots, "C6");
        }, "D9:D10 F13:F14 D9>Source!$H$1+$A$1", second);
        yield return new((pivots, _) =>
        {
            AddFilter(pivots);
            GetFirstPivotTable(pivots).ReportFilters.Clear();
        }, first, second);

        // The new source has no column for the filter, so the pivot table moves two rows up.
        yield return new((pivots, source) =>
        {
            AddFilter(pivots);
            source.Cell("A1").Value = "New name";
            GetFirstPivotTable(pivots).PivotCache.Refresh();
        }, first, second);
        yield return new((pivots, source) =>
        {
            AddFilter(pivots);
            GetFirstPivotTable(pivots).PivotCache.Refresh();
        }, "C7:C8 E11:E12 C7>Source!$H$1+$A$1", second);

        // The areas stay, because the pivot tables stay.
        yield return new((pivots, _) => pivots.Row(30).InsertRowsAbove(1), first, second);
        yield return new((pivots, _) => pivots.Row(5).Clear(), first, second);
        yield return new((_, source) => source.Row(1).InsertRowsAbove(1), "C5:C6 E9:E10 C5>Source!$H$2+$A$1", "K5:K6 K5>Source!$H$2+$A$1");

        // A deleted pivot table has no conditional format.
        yield return new((pivots, _) => pivots.PivotTables.Delete("First"), "", second);
        yield return new((pivots, _) => pivots.PivotTables.DeleteAll(), "", "");
    }

    private static IXLPivotTable GetFirstPivotTable(IXLWorksheet pivots) => pivots.PivotTables.PivotTable("First");

    private static void SetTargetCell(IXLWorksheet pivots, string cell) => GetFirstPivotTable(pivots).TargetCell = pivots.Cell(cell);

    private static void AddFilter(IXLWorksheet pivots)
    {
        var pivotTable = GetFirstPivotTable(pivots);
        pivotTable.RowLabels.Clear();
        pivotTable.ReportFilters.Add("Name");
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

    [TestCaseSource(nameof(GetDataBarChanges))]
    [Issue("444")]
    public void Both_parts_of_a_data_bar_move_with_the_pivot_table(Action<IXLWorksheet> change, string[] expected)
    {
        using var file = CreateFile(withItems: false);
        AddDataBar(file);
        using var wb = new XLWorkbook(file);
        change(wb.Worksheet("Pivots"));

        // The second save finds the rules that the first one wrote.
        using var saved = new MemoryStream();
        wb.SaveAs(saved);
        Assert.AreEqual(expected, GetDataBar(saved));
        wb.SaveAs(saved);
        Assert.AreEqual(expected, GetDataBar(saved));
    }

    private static IEnumerable<TestCaseData<Action<IXLWorksheet>, string[]>> GetDataBarChanges()
    {
        yield return new(_ => { }, ["C5:C6 $A$1", "C5:C6 $A$1 80"]);
        yield return new(ws => ws.Row(1).InsertRowsAbove(1), ["C6:C7 $A$2", "C6:C7 $A$2 80"]);
        yield return new(ws => ws.Row(2).Delete(), ["C4:C5 $A$1", "C4:C5 $A$1 80"]);
        yield return new(ws => ws.Column(1).InsertColumnsBefore(1), ["D5:D6 $B$1", "D5:D6 $B$1 80"]);
        yield return new(ws => SetTargetCell(ws, "B9"), ["C10:C11 $A$1", "C10:C11 $A$1 80"]);
        yield return new(ws => ws.PivotTables.Delete("Second"), ["C5:C6 $A$1", "C5:C6 $A$1 80"]);
        yield return new(ws => ws.PivotTables.Delete("First"), []);
    }

    [Test]
    public void Rule_of_two_pivot_tables_stays_until_the_delete_of_both()
    {
        using var file = CreateFile(secondId: FirstId);
        using var wb = new XLWorkbook(file);
        var pivotTables = wb.Worksheet("Pivots").PivotTables;
        const string otherRule = "K5:K6 K5>Source!$H$1+$A$1";

        using var saved = new MemoryStream();
        pivotTables.Delete("First");
        wb.SaveAs(saved);
        Assert.AreEqual(new[] { "C5:C6 E9:E10 C5>Source!$H$1+$A$1", otherRule }, GetRules(saved));

        pivotTables.Delete("Second");
        wb.SaveAs(saved);
        Assert.AreEqual(new[] { otherRule }, GetRules(saved));
    }

    /// <summary>
    /// Create a file with two pivot tables in the sheet <c>Pivots</c>. Each one has a rule in the extension list of the sheet.
    /// </summary>
    /// <param name="withItems">Does a pivot table have an item with the id of its rule?</param>
    /// <param name="secondId">The id in the item of the second pivot table.</param>
    private static MemoryStream CreateFile(bool withItems = true, string secondId = SecondId)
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
            var id = definition.Name!.Value == "First" ? FirstId.ToLowerInvariant() : secondId;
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
    /// Add a data bar to the first pivot table. The sheet has the rule, and the extension list has the options of Excel 2010.
    /// </summary>
    private static void AddDataBar(MemoryStream stream)
    {
        const string id = "{CCCCCCCC-2222-3333-4444-555555555555}";
        using var package = SpreadsheetDocument.Open(stream, true);
        var worksheet = GetWorksheet(package);
        worksheet.InsertAfter(
            new ConditionalFormatting(
                "<conditionalFormatting xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" pivot=\"1\" sqref=\"C5:C6\">" +
                "<cfRule type=\"dataBar\" priority=\"3\"><dataBar><cfvo type=\"formula\" val=\"$A$1\"/><cfvo type=\"max\"/><color rgb=\"FF638EC6\"/></dataBar>" +
                "<extLst><ext uri=\"{B025F937-C7B1-47D3-B67F-A62EFF666E3E}\" xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\">" +
                $"<x14:id>{id}</x14:id></ext></extLst></cfRule></conditionalFormatting>"),
            worksheet.GetFirstChild<SheetData>());
        worksheet.Descendants<X14.ConditionalFormattings>().Single().InnerXml +=
            "<x14:conditionalFormatting xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\" xmlns:xm=\"http://schemas.microsoft.com/office/excel/2006/main\" pivot=\"1\">" +
            $"<x14:cfRule type=\"dataBar\" id=\"{id}\"><x14:dataBar minLength=\"0\" maxLength=\"80\"><x14:cfvo type=\"formula\"><xm:f>$A$1</xm:f></x14:cfvo><x14:cfvo type=\"autoMax\"/>" +
            "</x14:dataBar></x14:cfRule><xm:sqref>C5:C6</xm:sqref></x14:conditionalFormatting>";
        worksheet.Save();

        var definition = worksheet.WorksheetPart!.PivotTableParts.Select(part => part.PivotTableDefinition!).Single(x => x.Name!.Value == "First");
        definition.ConditionalFormats = new DocumentFormat.OpenXml.Spreadsheet.ConditionalFormats(
            "<conditionalFormats xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" count=\"1\"><conditionalFormat priority=\"3\">" +
            "<pivotAreas count=\"1\"><pivotArea type=\"data\" outline=\"0\" collapsedLevelsAreSubtotals=\"1\" fieldPosition=\"0\"/></pivotAreas>" +
            "</conditionalFormat></conditionalFormats>");
        definition.Save();
    }

    /// <summary>
    /// Get the areas and the thresholds of the rule in the sheet and of its extension. The extension also has the length of the bar.
    /// </summary>
    private static List<string> GetDataBar(MemoryStream stream)
    {
        using var package = SpreadsheetDocument.Open(stream, false);
        var worksheet = GetWorksheet(package);
        var rules = worksheet.Descendants<DataBar>()
            .Select(bar => $"{bar.Ancestors<ConditionalFormatting>().Single().SequenceOfReferences!.InnerText} {bar.GetFirstChild<ConditionalFormatValueObject>()!.Val}");
        var extensions = worksheet.Descendants<X14.DataBar>()
            .Select(bar => $"{bar.Ancestors<X14.ConditionalFormatting>().Single().GetFirstChild<OfficeExcel.ReferenceSequence>()!.Text} {bar.Descendants<OfficeExcel.Formula>().Single().Text} {bar.MaxLength}");
        return [.. rules, .. extensions];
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
