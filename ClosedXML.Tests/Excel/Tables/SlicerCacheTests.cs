using System;
using System.IO;
using System.Linq;
using ClosedXML.Excel;
using ClosedXML.Excel.Exceptions;
using ClosedXML.Tests.Utils;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using NUnit.Framework;
using X14 = DocumentFormat.OpenXml.Office2010.Excel;
using X15 = DocumentFormat.OpenXml.Office2013.Excel;

namespace ClosedXML.Tests.Excel.Tables;

/// <summary>
/// Tests of the caches of slicers and timelines after a delete of their sheets. A sheet has the slicers, and the workbook
/// has the caches.
/// </summary>
[TestFixture]
internal class SlicerCacheTests
{
    private static readonly TestCaseData[] Changes = new (string Name, Action<XLWorkbook> Change, string[] Caches, string[] Slicers)[]
    {
        ("no change", _ => { }, ["a", "x", "pivot", "time"], ["a", "pivot", "a2", "x"]),
        ("delete of the first sheet with slicers", wb => wb.Worksheet("First").Delete(), ["a", "x"], ["a2", "x"]),
        ("delete of the second sheet with slicers", wb => wb.Worksheet("Second").Delete(), ["a", "pivot", "time"], ["a", "pivot"]),
        ("delete of all slicers", wb =>
        {
            wb.Worksheet("First").Delete();
            wb.Worksheet("Second").Delete();
        }, [], []),
        ("delete of a sheet with a copy", wb =>
        {
            // A copy of a sheet has no slicers.
            wb.Worksheet("First").CopyTo("Copy");
            wb.Worksheet("First").Delete();
        }, ["a", "x"], ["a2", "x"]),
        ("copy of the table", wb =>
        {
            wb.Table("T").CopyTo(wb.AddWorksheet("Copy"));
            wb.Worksheet("Second").Delete();
        }, ["a", "pivot", "time"], ["a", "pivot"]),
        ("delete of the table", wb => wb.Worksheet("Data").Tables.Remove("T"), ["x", "pivot", "time"], ["pivot", "x"]),
        ("delete of the table and of the sheet with its other slicer", wb =>
        {
            wb.Worksheet("Data").Tables.Remove("T");
            wb.Worksheet("Second").Delete();
        }, ["pivot", "time"], ["pivot"]),
        ("delete of the sheet with the tables", wb => wb.Worksheet("Data").Delete(), ["pivot", "time"], ["pivot"])
    }.Select(data => new TestCaseData(data.Change, data.Caches, data.Slicers).SetArgDisplayNames(data.Name)).ToArray();

    [TestCaseSource(nameof(Changes))]
    [Issue("287")]
    public void Save_keeps_only_the_caches_that_a_slicer_uses(Action<XLWorkbook> change, string[] caches, string[] slicers)
    {
        using var file = CreateFile();
        using var wb = new XLWorkbook(file);
        change(wb);

        using var saved = PackageEditor.Save(wb);
        AssertCaches(saved, caches, slicers);

        // The next save starts again from the loaded file.
        using var savedAgain = PackageEditor.Save(wb);
        AssertCaches(savedAgain, caches, slicers);

        // The result has the same parts after a load.
        using var loaded = new XLWorkbook(saved);
        using var savedAfterLoad = PackageEditor.Save(loaded);
        AssertCaches(savedAfterLoad, caches, slicers);
    }

    [Test]
    [Issue("287")]
    public void Save_in_place_deletes_the_caches_after_a_failed_save([Values] bool isFailedSave)
    {
        using var file = CreateFile();
        using (var wb = new XLWorkbook(file))
        {
            wb.Worksheet("First").Delete();
            if (isFailedSave)
            {
                AddTableWithoutData(wb);
                Assert.Throws<EmptyTableException>(() => wb.Save());
                wb.Worksheet("Failing").Delete();
            }

            wb.Save(validate: true);
        }

        AssertCaches(file, ["a", "x"], ["a2", "x"]);
    }

    [Test]
    [Issue("287")]
    public void Failed_save_keeps_the_names_of_the_caches_in_the_workbook()
    {
        using var file = CreateFile();
        using var wb = new XLWorkbook(file);
        var names = wb.DefinedNames.Select(name => name.Name).ToList();
        wb.Worksheet("First").Delete();

        AddTableWithoutData(wb);
        Assert.Throws<EmptyTableException>(() => PackageEditor.Save(wb));
        CollectionAssert.AreEquivalent(names, wb.DefinedNames.Select(name => name.Name));

        wb.Worksheet("Failing").Delete();
        AssertCaches(PackageEditor.Save(wb), ["a", "x"], ["a2", "x"]);
    }

    /// <summary>
    /// Adds a table that makes each save fail.
    /// </summary>
    private static void AddTableWithoutData(XLWorkbook wb)
    {
        var ws = wb.AddWorksheet("Failing");
        ws.Cell("A1").InsertData(new[] { "h", "1" });
        ws.Range("A1:A2").CreateTable();
        ws.Row(2).Delete();
    }

    /// <summary>
    /// Creates a file with the tables <c>T</c> and <c>U</c> and a pivot table. The sheet <c>First</c> has the slicer <c>a</c>
    /// of the table <c>T</c>, a slicer and a timeline of the pivot table. The sheet <c>Second</c> has the slicer <c>a2</c> with
    /// the same cache as <c>a</c>, and the slicer <c>x</c> of the table <c>U</c>.
    /// </summary>
    private static MemoryStream CreateFile()
    {
        var file = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var data = wb.AddWorksheet("Data");
            data.Cell("A1").InsertData(new object[] { new object[] { "a", "b" }, new object[] { "k", 2 } });
            data.Range("A1:B2").CreateTable("T");
            data.Cell("D1").InsertData(new object[] { new object[] { "x" }, new object[] { "k" } });
            data.Range("D1:D2").CreateTable("U");
            wb.AddWorksheet("First");
            wb.AddWorksheet("Second");
            var pivotSheet = wb.AddWorksheet("Pivot");
            pivotSheet.Cell("F1").InsertData(new object[] { new object[] { "p", "time" }, new object[] { "k", new DateTime(2024, 1, 1) } });
            pivotSheet.PivotTables.Add("PT", pivotSheet.Cell("A1"), pivotSheet.Range("F1:G2")).RowLabels.Add("p");
            wb.SaveAs(file, validate: true);
        }

        using (var document = SpreadsheetDocument.Open(file, true))
        {
            var workbookPart = document.WorkbookPart!;
            var workbook = workbookPart.Workbook!;
            workbook.DefinedNames ??= new DefinedNames();
            var pivotCacheId = workbook.PivotCaches!.Elements<PivotCache>().Single().CacheId!.Value;
            var pivotSheetId = workbook.Sheets!.Elements<Sheet>().Single(sheet => sheet.Name == "Pivot").SheetId!.Value;

            var tableCaches = new X15.SlicerCaches();
            foreach (var (name, table) in new[] { ("a", GetTable("T")), ("x", GetTable("U")) })
            {
                var tableCache = new X15.TableSlicerCache { TableId = table.Id, Column = table.TableColumns!.Elements<TableColumn>().First().Id };
                AddSlicerCache(tableCaches, name, new X14.SlicerCacheDefinitionExtensionList(
                    new SlicerCacheDefinitionExtension(tableCache) { Uri = "{2F2917AC-EB37-4324-AD4E-5DD8C200BD13}" }));
            }

            var pivotCaches = new X14.SlicerCaches();
            AddSlicerCache(pivotCaches, "pivot",
                new X14.SlicerCachePivotTables(new X14.SlicerCachePivotTable { TabId = pivotSheetId, Name = "PT" }),
                new X14.SlicerCacheData(new X14.TabularSlicerCache(
                    new X14.TabularSlicerCacheItems(new X14.TabularSlicerCacheItem { Atom = 0, IsSelected = true }) { Count = 1 }) { PivotCacheId = pivotCacheId }));

            var timelineCachePart = workbookPart.AddNewPart<TimeLineCachePart>();
            timelineCachePart.TimelineCacheDefinition = new X15.TimelineCacheDefinition(
                new X15.TimelineCachePivotTables(new X15.TimelineCachePivotTable { TabId = pivotSheetId, Name = "PT" }),
                new X15.TimelineState(new X15.BoundsTimelineRange { StartDate = new DateTime(2024, 1, 1), EndDate = new DateTime(2025, 1, 1) })
                {
                    MinimalRefreshVersion = 6,
                    LastRefreshVersion = 6,
                    PivotCacheId = pivotCacheId,
                    FilterType = PivotFilterValues.Unknown
                })
            {
                Name = "Cache_time",
                SourceName = "time"
            };
            workbook.DefinedNames.AppendChild(new DefinedName("#N/A") { Name = "Cache_time" });
            var timelineCaches = new X15.TimelineCacheReferences(new X15.TimelineCacheReference { Id = workbookPart.GetIdOfPart(timelineCachePart) });

            workbook.AppendChild(new WorkbookExtensionList(
                new WorkbookExtension(pivotCaches) { Uri = "{BBE1A952-AA13-448e-AADC-164F8A28A991}" },
                new WorkbookExtension(tableCaches) { Uri = "{46BE6895-7355-4a93-B00E-2C351335B9C9}" },
                new WorkbookExtension(timelineCaches) { Uri = "{D0CA8CA8-9F24-4464-BF8E-62219DCF47F9}" }));

            AddSlicers("First", [("a", "a"), ("pivot", "pivot")], "time");
            AddSlicers("Second", [("a2", "a"), ("x", "x")]);

            Table GetTable(string name) => workbookPart.WorksheetParts.SelectMany(part => part.TableDefinitionParts).Select(part => part.Table!).Single(table => table.Name == name);

            void AddSlicerCache(OpenXmlElement references, string name, params OpenXmlElement[] content)
            {
                var part = workbookPart.AddNewPart<SlicerCachePart>();
                part.SlicerCacheDefinition = new X14.SlicerCacheDefinition(content) { Name = "Cache_" + name, SourceName = name };
                references.AppendChild(new X14.SlicerCache { Id = workbookPart.GetIdOfPart(part) });
                workbook.DefinedNames.AppendChild(new DefinedName("#N/A") { Name = "Cache_" + name });
            }

            void AddSlicers(string sheetName, (string Name, string Cache)[] slicers, string timeline = null)
            {
                var worksheetPart = (WorksheetPart)workbookPart.GetPartById(workbook.Sheets!.Elements<Sheet>().Single(sheet => sheet.Name == sheetName).Id!);
                var slicersPart = worksheetPart.AddNewPart<SlicersPart>();
                slicersPart.Slicers = new X14.Slicers(slicers.Select(slicer => new X14.Slicer { Name = slicer.Name, Cache = "Cache_" + slicer.Cache, RowHeight = 241300 }));
                var extensions = new WorksheetExtensionList(
                    new WorksheetExtension(new X14.SlicerList(new X14.SlicerRef { Id = worksheetPart.GetIdOfPart(slicersPart) })) { Uri = "{3A4CF648-6AED-40f4-86FF-DC5316D8AED3}" });
                if (timeline is not null)
                {
                    var timelinePart = worksheetPart.AddNewPart<TimeLinePart>();
                    timelinePart.Timelines = new X15.Timelines(new X15.Timeline { Name = timeline, Cache = "Cache_" + timeline, Caption = timeline, Level = 2, SelectionLevel = 2 });
                    extensions.AppendChild(new WorksheetExtension(
                        new X15.TimelineReferences(new X15.TimelineReference { Id = worksheetPart.GetIdOfPart(timelinePart) })) { Uri = "{7E03D99C-DC04-49d9-9315-930204A7B6E9}" });
                }

                worksheetPart.Worksheet!.AppendChild(extensions);
            }
        }

        AssertCaches(file, ["a", "x", "pivot", "time"], ["a", "pivot", "a2", "x"]);
        return file;
    }

    /// <summary>
    /// Check the parts, the references and the defined names of the caches. The name <c>time</c> is a timeline cache.
    /// </summary>
    private static void AssertCaches(MemoryStream file, string[] caches, string[] slicers)
    {
        file.Position = 0;
        using var document = SpreadsheetDocument.Open(file, false);
        var workbookPart = document.WorkbookPart!;
        var workbook = workbookPart.Workbook!;
        var names = caches.Select(name => "Cache_" + name).ToList();
        CollectionAssert.AreEquivalent(names, workbookPart.GetPartsOfType<SlicerCachePart>().Select(part => part.SlicerCacheDefinition!.Name!.Value)
            .Concat(workbookPart.GetPartsOfType<TimeLineCachePart>().Select(part => part.TimelineCacheDefinition!.Name!.Value)));
        CollectionAssert.AreEquivalent(names, workbook.Descendants<X14.SlicerCache>().Select(cache => ((SlicerCachePart)workbookPart.GetPartById(cache.Id!)).SlicerCacheDefinition!.Name!.Value)
            .Concat(workbook.Descendants<X15.TimelineCacheReference>().Select(cache => ((TimeLineCachePart)workbookPart.GetPartById(cache.Id!)).TimelineCacheDefinition!.Name!.Value)));
        CollectionAssert.AreEquivalent(names, workbook.Descendants<DefinedName>().Select(name => name.Name!.Value));
        Assert.IsTrue(workbook.Descendants<WorkbookExtension>().All(extension => extension.Descendants<X14.SlicerCache>().Any() || extension.Descendants<X15.TimelineCacheReference>().Any()));
        CollectionAssert.AreEquivalent(slicers, workbookPart.WorksheetParts.SelectMany(part => part.SlicersParts).SelectMany(part => part.Slicers!.Elements<X14.Slicer>()).Select(slicer => slicer.Name!.Value));
        Assert.AreEqual(caches.Contains("time") ? 1 : 0, workbookPart.WorksheetParts.SelectMany(part => part.TimeLineParts).Count());
    }
}
