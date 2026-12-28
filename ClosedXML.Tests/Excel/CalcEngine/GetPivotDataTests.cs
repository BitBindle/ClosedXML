using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

[TestFixture]
[SetCulture("en-US")]
[Issue("338")]
public class GetPivotDataTests
{
    /// <summary>
    /// The sheet <c>GPD</c> has formulas with the results of Excel. Each other sheet has a pivot table. The workbook is a file of
    /// the repository DnaCalc.
    /// </summary>
    private const string RecordedResults = @"Other\PivotTable\GetPivotData\RecordedResults.xlsx";

    private const string ValuesInRows = @"Other\PivotTable\GetPivotData\ValuesInRows.xlsx";

    [Test]
    public void Formulas_have_the_recorded_results_of_Excel()
    {
        using var wb = Load();
        var formulaCells = wb.Worksheet("GPD").CellsUsed(c => c.HasFormula).ToList();
        var expected = formulaCells.ToDictionary(c => c.Address, c => c.CachedValue);
        wb.RecalculateAllFormulas();

        var differences = new List<string>();
        foreach (var cell in formulaCells)
        {
            var recorded = expected[cell.Address];
            var isEqual = recorded.IsNumber && cell.Value.IsNumber
                ? Math.Abs(recorded.GetNumber() - cell.Value.GetNumber()) < 1e-9
                : recorded.Equals(cell.Value);
            if (!isEqual)
                differences.Add($"{cell.Address}: {cell.FormulaA1} is {cell.Value}, but {recorded} in Excel.");
        }

        Assert.AreEqual(123, formulaCells.Count);
        Assert.IsEmpty(differences, string.Join("\n", differences));
    }

    [Test]
    public void Formula_is_calculated_again_after_a_change_of_a_cell_of_the_pivot_table()
    {
        using var wb = Load();
        var cell = wb.AddWorksheet().Cell("A1");
        cell.FormulaA1 = "GETPIVOTDATA(\"Amount\",PvOne!A3,\"Region\",\"East\")";
        Assert.AreEqual(2074.5, cell.Value);

        wb.Worksheet("PvOne").Cell("B4").Value = 5;

        Assert.AreEqual(5, cell.Value);
    }

    [Test]
    public void Formula_can_be_on_the_sheet_of_the_pivot_table()
    {
        using var wb = Load();
        var ws = wb.Worksheet("PvOne");
        ws.Cell("E1").FormulaA1 = "GETPIVOTDATA(\"Amount\",$A$3,\"Region\",\"East\")";
        ws.Cell("E2").FormulaA1 = "E1*2";
        Assert.AreEqual(4149, ws.Cell("E2").Value);

        ws.Cell("B4").Value = 5;

        Assert.AreEqual(5, ws.Cell("E1").Value);
        Assert.AreEqual(10, ws.Cell("E2").Value);
        Assert.DoesNotThrow(() => wb.RecalculateAllFormulas());
    }

    private static IEnumerable<TestCaseData> Changes()
    {
        yield return Create("PvOne", "add of a label", pt => pt.RowLabels.Add("Product"));
        yield return Create("PvOne", "removal of the label", pt => pt.RowLabels.Remove("Region"));
        yield return Create("PvOne", "removal of all labels", pt => pt.RowLabels.Clear());
        yield return Create("PvOne", "new value field", pt => pt.Values.Add("Units"));
        yield return Create("PvOne", "different value field", pt => { pt.Values.Clear(); pt.Values.Add("Units", "Sum of Amount"); });
        yield return Create("PvOne", "function of the value field", pt => pt.Values.Get(0).SetSummaryFormula(XLPivotSummary.Average));
        yield return Create("PvOne", "calculation of the value field", pt => pt.Values.Get(0).Calculation = XLPivotCalculation.PercentageOfTotal);
        yield return Create("PvOne", "base field of the value field", pt => pt.Values.Get(0).SetBaseFieldName("Region"));
        yield return Create("PvOne", "base item of the value field", pt => pt.Values.Get(0).SetBaseFieldName("Region").SetBaseItemValue("East"));
        yield return Create("PvOne", "base item as calculation item", pt => pt.Values.Get(0).CalculationItem = XLPivotCalculationItem.Previous);
        yield return Create("PvOne", "place of the subtotals", pt => pt.RowLabels.Get("Region").SetSubtotalsAtTop(false));
        yield return Create("PvOne", "new subtotal", pt => pt.RowLabels.Get("Region").AddSubtotal(XLSubtotalFunction.Average));
        yield return Create("PvOne", "hidden grand totals of the rows", pt => pt.SetShowGrandTotalsRows(false));
        yield return Create("PvOne", "hidden grand totals of the columns", pt => pt.SetShowGrandTotalsColumns(false));
        yield return Create("PvOne", "hidden items in the subtotals", pt => pt.SetFilteredItemsInSubtotals());
        yield return Create("PvOne", "collapsed items", pt => pt.RowLabels.Get("Region").SetCollapsed(true));
        yield return Create("PvOne", "new report filter", pt => pt.ReportFilters.Add("Product"));
        yield return Create("PvOne", "new place", pt => pt.TargetCell = pt.Worksheet.Cell("D3"));
        yield return Create("PvOne", "refresh", pt => pt.PivotCache.Refresh());
        yield return Create("PvOne", "delete of a row", pt => pt.Worksheet.Row(5).Delete());
        yield return Create("PvOne", "insert of a row", pt => pt.Worksheet.Row(5).InsertRowsAbove(1));
        yield return Create("PvTwoData", "removal of one of two value fields", pt => pt.Values.Remove(pt.Values.Get(0).CustomName));
        yield return Create("PvFilter", "new selected item", pt => pt.ReportFilters.Get("Product").AddSelectedValue("Beta"));
        yield return Create("PvFilter", "removal of the report filter", pt => pt.ReportFilters.Remove("Product"));
        yield return Create("PvFilter", "removal of all report filters", pt => pt.ReportFilters.Clear());

        static TestCaseData Create(string sheetName, string name, Action<IXLPivotTable> change)
        {
            return new TestCaseData(sheetName, change).SetArgDisplayNames(sheetName, name);
        }
    }

    [TestCaseSource(nameof(Changes))]
    public void Changed_pivot_table_has_no_values_before_the_refresh_in_Excel(string sheetName, Action<IXLPivotTable> change)
    {
        // A save reads the file again, so the stream stays open.
        using var file = GetFile(RecordedResults);
        using var wb = new XLWorkbook(file);
        var pivotTable = wb.Worksheet(sheetName).PivotTables.Single();
        var dataField = sheetName == "PvTwoData" ? pivotTable.Values.Get(1).CustomName : pivotTable.Values.Get(0).CustomName;
        var formulas = new[] { $"GETPIVOTDATA(\"{dataField}\",{sheetName}!A3:Z40,\"Region\",\"East\")", $"GETPIVOTDATA(\"{dataField}\",{sheetName}!A3:Z40)" };
        var cells = wb.AddWorksheet("Results").Range("A1:A2").Cells().ToList();
        for (var i = 0; i < cells.Count; ++i)
        {
            cells[i].FormulaA1 = formulas[i];
            Assert.IsTrue(cells[i].Value.IsNumber);
        }

        change(pivotTable);

        AssertResults(wb);
        using var saved = new MemoryStream();
        wb.SaveAs(saved);
        using var loaded = new XLWorkbook(saved);
        loaded.RecalculateAllFormulas();
        AssertResults(loaded);

        static void AssertResults(XLWorkbook workbook)
        {
            foreach (var cell in workbook.Worksheet("Results").Range("A1:A2").Cells())
                Assert.AreEqual((XLCellValue)XLError.CellReference, cell.Value);
        }
    }

    [Test]
    public void Refused_change_keeps_the_values()
    {
        using var wb = Load();
        var value = wb.Worksheet("PvOne").PivotTables.Single().Values.Single();

        Assert.Throws<ArgumentOutOfRangeException>(() => value.SetBaseFieldName("Unknown"));
        Assert.Catch(() => value.CalculationItem = (XLPivotCalculationItem)99);

        Assert.AreEqual(2074.5, wb.Evaluate("GETPIVOTDATA(\"Amount\",PvOne!A3,\"Region\",\"East\")"));
    }

    [TestCase(false)]
    [TestCase(true)]
    public void Subtotal_with_a_selected_function_is_an_error(bool isCollapsed)
    {
        const string formula = "GETPIVOTDATA(\"Amount\",PvTwoRowCompact!A3,\"Region\",\"East\")";
        using var file = GetFile(RecordedResults);
        using var original = new XLWorkbook(file);
        Assert.AreEqual(2074.5, original.Evaluate(formula));

        file.Position = 0;
        PackageEditor.Edit(file, "xl/pivotTables/pivotTable5.xml", xml =>
        {
            var definition = XElement.Parse(xml);
            var field = definition.Element(XName.Get("pivotFields", PackageEditor.Main))!.Elements().First();
            field.SetAttributeValue("defaultSubtotal", 0);
            field.SetAttributeValue("avgSubtotal", 1);
            if (isCollapsed)
            {
                foreach (var item in field.Descendants(XName.Get("item", PackageEditor.Main)))
                    item.SetAttributeValue("sd", 0);
            }

            return definition.ToString();
        });
        using var changed = new XLWorkbook(file);
        Assert.AreEqual(XLError.CellReference, changed.Evaluate(formula));
    }

    [Test]
    [CancelAfter(20_000)]
    public void Nested_calls_are_read_one_time()
    {
        using var wb = Load();
        var formula = "PvOne!A3";
        for (var i = 0; i < 30; ++i)
            formula = $"GETPIVOTDATA(\"Amount\",{formula})";

        var cell = wb.AddWorksheet().Cell("A1");
        cell.FormulaA1 = formula;

        Assert.AreEqual((XLCellValue)XLError.CellReference, cell.Value);
    }

    // The sheet is a sheet of a workbook of Excel in the repository DnaCalc. The expected values are the values in its cells.
    [TestCase("\"Sum Amount\",A3,\"Region\",\"East\",\"Product\",\"Alpha\"", 691.5)]
    [TestCase("\"Sum Units\",A3,\"Region\",\"East\",\"Product\",\"Alpha\"", 7)]
    [TestCase("\"Units\",A3,\"Region\",\"East\",\"Product\",\"Beta\"", 9)]
    [TestCase("\"Sum Amount\",A3,\"Region\",\"East\"", 2074.5)]
    [TestCase("\"Sum Units\",A3,\"Region\",\"East\"", 26)]
    [TestCase("\"Sum Units\",A3,\"Region\",\"(blank)\"", 4)]
    [TestCase("\"Sum Amount\",A3", 7162.75)]
    [TestCase("\"Sum Units\",A3", 105)]
    [TestCase("\"Sum Units\",A3,\"Product\",\"Alpha\"", XLError.CellReference)]
    public void Value_fields_can_be_below_the_labels(string arguments, object expected)
    {
        using var file = GetFile(ValuesInRows);
        using var wb = new XLWorkbook(file);
        Assert.AreEqual(expected, wb.Worksheets.Last().Evaluate($"GETPIVOTDATA({arguments})"));

        // An item can have the number for a position without an item.
        file.Position = 0;
        PackageEditor.Edit(file, "xl/pivotTables/pivotTable48.xml", xml => Regex.Replace(xml, "(<i t=\"default\"[^>]*><x[^>]*>)", "$1<x v=\"1048832\"/>"));
        using var changed = new XLWorkbook(file);
        Assert.AreEqual(expected, changed.Worksheets.Last().Evaluate($"GETPIVOTDATA({arguments})"));
    }

    [TestCase("\"Units\"", XLError.CellReference)]
    [TestCase("\"Unknown\"", XLError.CellReference)]
    public void Pivot_table_can_have_fewer_fields_than_its_cache(string field, object expected)
    {
        using var file = GetFile(RecordedResults);
        PackageEditor.Edit(file, "xl/pivotTables/pivotTable1.xml", xml =>
        {
            var definition = XElement.Parse(xml);
            var fields = definition.Element(XName.Get("pivotFields", PackageEditor.Main))!;
            foreach (var pivotField in fields.Elements().Skip(4).ToList())
                pivotField.Remove();

            fields.SetAttributeValue("count", 4);
            return definition.ToString();
        });
        using var wb = new XLWorkbook(file);

        Assert.AreEqual(2074.5, wb.Evaluate("GETPIVOTDATA(\"Amount\",PvOne!A3,\"Region\",\"East\")"));
        Assert.AreEqual(expected, wb.Evaluate($"GETPIVOTDATA(\"Amount\",PvOne!A3,{field},1)"));
    }

    [TestCase("SUM(GETPIVOTDATA(\"Amount\",PvOne!A3,\"Region\",{\"East\",\"North\"}))", 2074.5 + 659.5)]
    [TestCase("GETPIVOTDATA(\"Amount\",PvFilter!A3,\"Product\",\"Alpha\",\"Region\",\"East\")", 691.5)]
    [TestCase("GETPIVOTDATA(\"Amount\",PvPair!A3:B5,\"Region\",\"East\")", 2074.5)]
    [TestCase("GETPIVOTDATA(\"Amount\",PvPair!E4,\"Product\",\"Beta\")", 2302)]
    [TestCase("GETPIVOTDATA(\"Amount\",PvPair!B4:D4,\"Region\",\"East\")", XLError.CellReference)]
    [TestCase("GETPIVOTDATA(\"Amount\",PvOne!A3,\"Region\")", XLError.CellReference)]
    [TestCase("GETPIVOTDATA(PvOne!A3,\"East\")", XLError.NoValueAvailable)]
    [TestCase("GETPIVOTDATA(PvOne!Z3,\"East\")", XLError.CellReference)]
    public void Reference_selects_the_pivot_table(string formula, object expected)
    {
        using var wb = Load();
        Assert.AreEqual(expected, wb.Evaluate(formula));
    }

    [Test]
    public void Item_can_have_the_name_of_the_user()
    {
        using var file = GetFile(RecordedResults);
        PackageEditor.Edit(file, "xl/pivotTables/pivotTable1.xml", xml => xml.Replace("<item x=\"2\"/>", "<item n=\"Orient\" x=\"2\"/>"));
        using var wb = new XLWorkbook(file);

        Assert.AreEqual(2074.5, wb.Evaluate("GETPIVOTDATA(\"Amount\",PvOne!A3,\"Region\",\"orient\")"));
    }

    [TestCase("TRUE")]
    [TestCase("\"true\"")]
    public void Item_can_be_a_logical_value(string item)
    {
        using var file = GetFile(RecordedResults);
        PackageEditor.Edit(file, "xl/pivotCache/pivotCacheDefinition1.xml", xml => xml.Replace("<s v=\"East\"/>", "<b v=\"1\"/>"));
        using var wb = new XLWorkbook(file);

        Assert.AreEqual(2074.5, wb.Evaluate($"GETPIVOTDATA(\"Amount\",PvOne!A3,\"Region\",{item})"));
    }

    // The minus sign of this culture in .NET is not a hyphen.
    [TestCase("-5", "-5")]
    [TestCase("-5", "\"-5\"")]
    [TestCase("-5", "-5&\"\"")]
    [TestCase("0.30000000000000004", "0.3&\"\"")]
    [SetCulture("sv-SE")]
    [Issue("453")]
    public void Item_can_be_a_number(string number, string item)
    {
        using var file = GetFile(RecordedResults);
        PackageEditor.Edit(file, "xl/pivotCache/pivotCacheDefinition1.xml", xml => xml.Replace("<s v=\"East\"/>", $"<n v=\"{number}\"/>"));
        using var wb = new XLWorkbook(file);

        Assert.AreEqual(2074.5, wb.Evaluate($"GETPIVOTDATA(\"Amount\",PvOne!A3,\"Region\",{item})"));
    }

    // The text of a number or of a date depends on the culture.
    [TestCase("<n v=\"1.5\"/>", "1.5")]
    [TestCase("<d v=\"2026-01-02T00:00:00\"/>", "1/2/2026")]
    [Issue("453")]
    public void Text_of_an_item_has_a_record_of_the_culture(string item, string text)
    {
        using var file = GetFile(RecordedResults);
        PackageEditor.Edit(file, "xl/pivotCache/pivotCacheDefinition1.xml", xml => xml.Replace("<s v=\"East\"/>", item));
        using var wb = new XLWorkbook(file);
        var cell = wb.AddWorksheet().Cell("A1");
        cell.FormulaA1 = $"GETPIVOTDATA(\"Amount\",PvOne!A3,\"Region\",\"{text}\")";
        var records = new List<XLCalculationRecord>();

        wb.RecalculateAllFormulas(new List<IXLCell>(), records);

        Assert.AreEqual(2074.5, cell.CachedValue);
        CollectionAssert.AreEqual(new[] { XLCalculationRecordKind.LocaleOperation }, records.Where(r => Equals(r.Cell, cell)).Select(r => r.Kind));
    }

    private static MemoryStream GetFile(string path)
    {
        using var resource = TestHelper.GetStreamFromResource(TestHelper.GetResourcePath(path));
        var file = new MemoryStream();
        resource.CopyTo(file);
        file.Position = 0;
        return file;
    }

    private static XLWorkbook Load()
    {
        using var stream = TestHelper.GetStreamFromResource(TestHelper.GetResourcePath(RecordedResults));
        return new XLWorkbook(stream);
    }
}
