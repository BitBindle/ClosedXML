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
                ? System.Math.Abs(recorded.GetNumber() - cell.Value.GetNumber()) < 1e-9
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
    public void Changed_pivot_table_has_no_values_before_the_refresh_in_Excel()
    {
        using var wb = Load();
        const string formula = "GETPIVOTDATA(\"Amount\",PvOne!A3,\"Region\",\"East\")";
        Assert.AreEqual(2074.5, wb.Evaluate(formula));

        wb.Worksheet("PvOne").PivotTables.Single().RowLabels.Add("Product");

        Assert.AreEqual(XLError.CellReference, wb.Evaluate(formula));
    }

    [Test]
    public void Formula_is_calculated_again_after_a_change_of_the_labels()
    {
        using var wb = Load();
        var cell = wb.AddWorksheet().Cell("A1");
        cell.FormulaA1 = "GETPIVOTDATA(\"Amount\",PvOne!A3,\"Region\",\"East\")";
        Assert.AreEqual(2074.5, cell.Value);

        wb.Worksheet("PvOne").PivotTables.Single().RowLabels.Add("Product");

        Assert.AreEqual(XLError.CellReference, cell.Value);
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
