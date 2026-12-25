using System.Collections.Generic;
using System.Linq;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.PivotTables;

/// <summary>
/// Tests for classes that implement <c>IXLPivotSource</c>.
/// </summary>
[TestFixture]
internal class XLPivotSourceTests
{
    [Test]
    public void Can_load_and_save_all_source_types()
    {
        // The test files contains all possible pivot cache sources. The output is mangled, but
        // Excel can open it and use refresh on each pivot table. External workbook is in the same
        // directory: PivotTable-AllSources-external-data.xlsx.
        // The pivot table that uses connection has a connection to the external workbook
        // PivotTable-AllSources-external-data.xlsx. The connection uses an absolute path, so it
        // needs to be updated according to real directory. Doesn't affect CI, because connection
        // is not actually used to get data.
        // Scenario doesn't throw on refresh, but it incomplete. The cache source is correct though.
        //
        // Open the workbook and click Pivot Table Analyze - Refresh - Refresh All. It shouldn't
        // report an error.
        TestHelper.LoadSaveAndCompare(
            @"Other\PivotTable\Sources\PivotTable-AllSources-input.xlsx",
            @"Other\PivotTable\Sources\PivotTable-AllSources-output.xlsx");
    }

    /// <summary>
    /// The new file has no part of the cache, so the save creates each type of source.
    /// </summary>
    [Test]
    public void Copy_to_a_different_workbook_keeps_the_source()
    {
        using var stream = TestHelper.GetStreamFromResource(TestHelper.GetResourcePath(@"Other\PivotTable\Sources\PivotTable-AllSources-input.xlsx"));
        using var wb = new XLWorkbook(stream);
        using var other = new XLWorkbook();
        foreach (var ws in wb.Worksheets.Where(ws => ws.PivotTables.Any()))
            ws.CopyTo(other);

        // The new workbook does not have the connection of the source.
        using var saved = PackageEditor.Save(other, validate: false);

        using var loaded = new XLWorkbook(saved);
        var sources = GetSources(wb);
        CollectionAssert.IsSupersetOf(sources.Select(source => source.GetType()), new[]
        {
            typeof(XLPivotSourceReference), typeof(XLPivotSourceExternalWorkbook), typeof(XLPivotSourceConnection), typeof(XLPivotSourceConsolidation), typeof(XLPivotSourceScenario)
        });
        CollectionAssert.AreEquivalent(sources.Select(GetText), GetSources(loaded).Select(GetText));

        static List<IXLPivotSource> GetSources(XLWorkbook workbook)
        {
            return workbook.Worksheets.SelectMany(ws => ws.PivotTables).Select(pivotTable => ((XLPivotCache)pivotTable.PivotCache).Source).ToList();
        }

        static string GetText(IXLPivotSource source) => source switch
        {
            XLPivotSourceReference reference => $"{reference.Name} {reference.Area}",
            XLPivotSourceExternalWorkbook external => $"{external.RelId} {external.TableOrName} {external.Area}",
            XLPivotSourceConnection connection => $"connection {connection.ConnectionId}",
            XLPivotSourceConsolidation consolidation => string.Join(";", consolidation.Pages.Select(page => string.Join(",", page.PageItems))
                .Concat(consolidation.RangeSets.Select(set => $"{string.Join(",", set.Indexes)} {set.RelId} {set.TableOrName} {set.Area}"))),
            _ => source.GetType().Name,
        };
    }
}
