using System.Collections.Generic;
using System.IO;
using System.Linq;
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
        using var resource = TestHelper.GetStreamFromResource(TestHelper.GetResourcePath(RecordedResults));
        using var file = new MemoryStream();
        resource.CopyTo(file);
        PackageEditor.Edit(file, "xl/pivotTables/pivotTable1.xml", xml => xml.Replace("<item x=\"2\"/>", "<item n=\"Orient\" x=\"2\"/>"));
        using var wb = new XLWorkbook(file);

        Assert.AreEqual(2074.5, wb.Evaluate("GETPIVOTDATA(\"Amount\",PvOne!A3,\"Region\",\"orient\")"));
    }

    private static XLWorkbook Load()
    {
        using var stream = TestHelper.GetStreamFromResource(TestHelper.GetResourcePath(RecordedResults));
        return new XLWorkbook(stream);
    }
}
