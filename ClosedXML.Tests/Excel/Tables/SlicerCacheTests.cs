using System;
using System.Collections.Generic;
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
using NonVisualDrawingProperties = DocumentFormat.OpenXml.Drawing.Spreadsheet.NonVisualDrawingProperties;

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
        ("delete of the sheet with the tables", wb => wb.Worksheet("Data").Delete(), ["pivot", "time"], ["pivot"]),
        ("delete of the sheet with the pivot table", wb => wb.Worksheet("Pivot").Delete(), ["a", "x"], ["a", "a2", "x"]),
        ("delete of the pivot table", wb => wb.Worksheet("Pivot").PivotTables.Delete("PT"), ["a", "x"], ["a", "a2", "x"])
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

        // The next save starts from the result of the last save.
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

    private static readonly TestCaseData[] PivotTableChanges = new (string Name, Action<XLWorkbook> Change, string References)[]
    {
        ("no change", _ => { }, "Pivot!PT,Pivot2!PT2"),
        ("delete of one sheet", wb => wb.Worksheet("Pivot").Delete(), "Pivot2!PT2"),
        ("delete of the other sheet", wb => wb.Worksheet("Pivot2").Delete(), "Pivot!PT"),
        ("delete of one pivot table", wb => wb.Worksheet("Pivot").PivotTables.Delete("PT"), "Pivot2!PT2"),
        ("new pivot table with the name of a deleted one", wb =>
        {
            var pivotTables = wb.Worksheet("Pivot").PivotTables;
            var cache = pivotTables.PivotTable("PT").PivotCache;
            pivotTables.Delete("PT");
            pivotTables.Add("PT", wb.Worksheet("Pivot").Cell("A1"), cache).RowLabels.Add("p");
        }, "Pivot2!PT2"),
        ("delete of the sheet with the source of the pivot tables", wb => wb.Worksheet("Source").Delete(), "Pivot!PT,Pivot2!PT2"),
        ("new name of a sheet", wb => wb.Worksheet("Pivot").Name = "New", "New!PT,Pivot2!PT2"),
        ("new name of a pivot table", wb => wb.Worksheet("Pivot").PivotTables.PivotTable("PT").Name = "New", "Pivot!New,Pivot2!PT2"),
        ("new position of a sheet", wb => wb.Worksheet("Pivot2").Position = 1, "Pivot!PT,Pivot2!PT2"),
        ("copy of a sheet", wb => wb.Worksheet("Pivot").CopyTo("Copy"), "Pivot!PT,Pivot2!PT2"),
        ("delete of a sheet with a copy", wb =>
        {
            wb.Worksheet("Pivot").CopyTo("Copy");
            wb.Worksheet("Pivot").Delete();
        }, "Pivot2!PT2"),
        ("delete of both pivot tables", wb =>
        {
            wb.Worksheet("Pivot").PivotTables.Delete("PT");
            wb.Worksheet("Pivot2").Delete();
        }, ""),
        ("delete of both sheets with a copy", wb =>
        {
            wb.Worksheet("Pivot").CopyTo("Copy");
            wb.Worksheet("Pivot").Delete();
            wb.Worksheet("Pivot2").Delete();
        }, "")
    }.Select(data => new TestCaseData(data.Change, data.References).SetArgDisplayNames(data.Name)).ToArray();

    [TestCaseSource(nameof(PivotTableChanges))]
    [Issue("298")]
    public void Save_keeps_only_the_references_to_pivot_tables_of_the_workbook(Action<XLWorkbook> change, string references)
    {
        using var file = CreateFile(hasTwoPivotTables: true);
        using var wb = new XLWorkbook(file);
        change(wb);

        using var saved = PackageEditor.Save(wb);
        AssertPivotTables(saved, references);

        // The next save starts from the result of the last save.
        using var savedAgain = PackageEditor.Save(wb);
        AssertPivotTables(savedAgain, references);

        // The result has the same parts after a load.
        using var loaded = new XLWorkbook(saved);
        using var savedAfterLoad = PackageEditor.Save(loaded);
        AssertPivotTables(savedAfterLoad, references);
    }

    [Test]
    [Issue("298")]
    public void Save_in_place_changes_the_references_after_a_failed_save([Values] bool isFailedSave, [Values] bool isDeleted)
    {
        using var file = CreateFile(hasTwoPivotTables: true);
        using (var wb = new XLWorkbook(file))
        {
            wb.Worksheet("Pivot2").PivotTables.PivotTable("PT2").Name = "New";
            wb.Worksheet("Pivot").Delete();
            if (isDeleted)
                wb.Worksheet("Pivot2").PivotTables.Delete("New");

            if (isFailedSave)
            {
                AddTableWithoutData(wb);
                Assert.Throws<EmptyTableException>(() => wb.Save());
                wb.Worksheet("Failing").Delete();
            }

            wb.Save(validate: true);
        }

        AssertPivotTables(file, isDeleted ? "" : "Pivot2!New");
    }

    /// <summary>
    /// The pivot tables <c>PT</c> and <c>PT2</c> are on the same sheet. The slicer and the timeline refer only to the pivot tables
    /// in <c>References</c>.
    /// </summary>
    private static readonly TestCaseData[] PivotTableNameChanges = new (string Name, string References, Action<XLWorkbook> Change, string Result)[]
    {
        ("free name", "PT,PT2", wb => UseNameOfDeletedPivotTable(wb), "Pivot!PT2"),
        ("free name without a reference", "PT2", wb => UseNameOfDeletedPivotTable(wb), ""),
        ("free name of a pivot table without a reference", "PT", wb => UseNameOfDeletedPivotTable(wb), "Pivot!PT2"),
        ("exchange", "PT,PT2", wb => ExchangeNames(wb), "Pivot!PT,Pivot!PT2"),
        ("exchange with one reference", "PT2", wb => ExchangeNames(wb), "Pivot!PT"),
        ("exchange before a delete", "PT,PT2", wb =>
        {
            ExchangeNames(wb);
            wb.Worksheet("Pivot").PivotTables.Delete("PT");
        }, "Pivot!PT2"),
        ("different case", "PT", wb => wb.Worksheet("Pivot").PivotTables.PivotTable("PT").Name = "pt", "Pivot!pt"),
        ("name with an escape sequence", "PT", wb => wb.Worksheet("Pivot").PivotTables.PivotTable("PT").Name = "P_x0041_", "Pivot!P_x005F_x0041_")
    }.Select(data => new TestCaseData(data.References, data.Change, data.Result).SetArgDisplayNames(data.Name)).ToArray();

    [TestCaseSource(nameof(PivotTableNameChanges))]
    [Issue("298")]
    public void Reference_follows_its_pivot_table_and_not_the_name(string references, Action<XLWorkbook> change, string result)
    {
        using var file = CreateFile(hasTwoPivotTables: true, hasOnePivotSheet: true, references);
        using var wb = new XLWorkbook(file);
        change(wb);

        using var saved = PackageEditor.Save(wb);
        AssertPivotTables(saved, result);
        using var savedAgain = PackageEditor.Save(wb);
        AssertPivotTables(savedAgain, result);
        using var loaded = new XLWorkbook(saved);
        using var savedAfterLoad = PackageEditor.Save(loaded);
        AssertPivotTables(savedAfterLoad, result);
    }

    private static readonly TestCaseData[] ChangesAroundFailedSave = new (string Name, string References, Action<XLWorkbook> Before, Action<XLWorkbook> After, string Result)[]
    {
        ("old name", "PT", wb => wb.Worksheet("Pivot").PivotTables.PivotTable("PT").Name = "New", wb => wb.Worksheet("Pivot").PivotTables.PivotTable("New").Name = "PT", "Pivot!PT"),
        ("third name", "PT", wb => wb.Worksheet("Pivot").PivotTables.PivotTable("PT").Name = "New", wb => wb.Worksheet("Pivot").PivotTables.PivotTable("New").Name = "Third", "Pivot!Third"),
        ("delete after a new name", "PT,PT2", wb => wb.Worksheet("Pivot").PivotTables.PivotTable("PT").Name = "New", wb => wb.Worksheet("Pivot").PivotTables.Delete("New"), "Pivot!PT2"),
        ("exchange", "PT", wb => ExchangeNames(wb), _ => { }, "Pivot!PT2"),
        ("exchange and back", "PT", wb => ExchangeNames(wb), wb => ExchangeNames(wb), "Pivot!PT"),
        ("free name", "PT2", wb => UseNameOfDeletedPivotTable(wb), _ => { }, ""),
        ("free name after the failed save", "PT,PT2", wb => wb.Worksheet("Pivot").PivotTables.Delete("PT2"), wb => wb.Worksheet("Pivot").PivotTables.PivotTable("PT").Name = "PT2", "Pivot!PT2"),
        ("new pivot table with the name of a deleted one", "PT", wb =>
        {
            var pivotTables = wb.Worksheet("Pivot").PivotTables;
            var cache = pivotTables.PivotTable("PT").PivotCache;
            pivotTables.Delete("PT");
            pivotTables.Add("PT", wb.Worksheet("Pivot").Cell("A1"), cache).RowLabels.Add("p");
        }, _ => { }, "")
    }.SelectMany(data => new[] { 1, 2 }.SelectMany(position => new[] { true, false }.Select(isInPlace =>
        new TestCaseData(data.References, data.Before, data.After, data.Result, position, isInPlace).SetArgDisplayNames(data.Name, position.ToString(), isInPlace.ToString())))).ToArray();

    /// <summary>
    /// The save fails before the sheet with the pivot tables, or between this sheet and the sheet with the slicers.
    /// </summary>
    [TestCaseSource(nameof(ChangesAroundFailedSave))]
    [Issue("298")]
    public void Reference_follows_its_pivot_table_after_a_failed_save(string references, Action<XLWorkbook> before, Action<XLWorkbook> after, string result, int failingPosition, bool isInPlace)
    {
        using var file = CreateFile(hasTwoPivotTables: true, hasOnePivotSheet: true, references);
        using (var wb = new XLWorkbook(file))
        {
            before(wb);
            wb.Worksheet("Pivot").Position = 1;
            AddTableWithoutData(wb);
            wb.Worksheet("Failing").Position = failingPosition;
            Assert.Throws<EmptyTableException>(() => SaveWorkbook());
            Assert.Throws<EmptyTableException>(() => SaveWorkbook());
            wb.Worksheet("Failing").Delete();
            after(wb);

            wb.Save(validate: true);

            void SaveWorkbook()
            {
                if (isInPlace)
                    wb.Save();
                else
                    PackageEditor.Save(wb).Dispose();
            }
        }

        AssertPivotTables(file, result);
    }

    [Test]
    [Issue("298")]
    public void Save_does_not_change_the_text_of_a_reference_without_a_new_name()
    {
        // The pivot table has the name PT.
        using var file = CreateFile(hasTwoPivotTables: true, hasOnePivotSheet: true, "P_x0054_");
        using var wb = new XLWorkbook(file);

        using var saved = PackageEditor.Save(wb);

        CollectionAssert.AreEqual(new[] { "P_x0054_", "P_x0054_" }, GetReferences(saved).Select(reference => reference.Name));
        wb.Worksheet("Pivot").PivotTables.PivotTable("PT").Name = "New";
        AssertPivotTables(PackageEditor.Save(wb), "Pivot!New");
    }

    /// <summary>
    /// A chart of the data model has a pivot table that is not on a worksheet. A slicer cache has the references to these pivot
    /// tables in its extension list, and their sheet ids have no meaning. A timeline cache uses the sheet id 0xFFFFFFFF.
    /// </summary>
    [Test]
    [Issue("298")]
    public void References_to_pivot_tables_without_a_worksheet_stay([Values] bool isDeleted, [Values(uint.MaxValue, 4u)] uint sheetId)
    {
        using var file = CreateFile(hasTwoPivotTables: true, hasOnePivotSheet: true, "PT");
        using (var document = SpreadsheetDocument.Open(file, true))
        {
            var workbookPart = document.WorkbookPart!;
            Assert.AreEqual("Pivot", workbookPart.Workbook!.Sheets!.Elements<Sheet>().Single(sheet => sheet.SheetId == 4u).Name!.Value);
            var slicerCache = workbookPart.GetPartsOfType<SlicerCachePart>().Select(part => part.SlicerCacheDefinition!).Single(cache => cache.Elements<X14.SlicerCachePivotTables>().Any());
            slicerCache.AppendChild(new X14.SlicerCacheDefinitionExtensionList(new SlicerCacheDefinitionExtension(
                new X15.SlicerCachePivotTables(new X14.SlicerCachePivotTable { TabId = sheetId, Name = "PT" })) { Uri = "{03082B11-2C62-411c-B77F-237D8FCFBE4C}" }));
            workbookPart.GetPartsOfType<TimeLineCachePart>().Single().TimelineCacheDefinition!.TimelineCachePivotTables!.AppendChild(
                new X15.TimelineCachePivotTable { TabId = uint.MaxValue, Name = "PT" });
        }

        using var wb = new XLWorkbook(file);
        if (isDeleted)
            wb.Worksheet("Pivot").PivotTables.Delete("PT");
        else
            wb.Worksheet("Pivot").PivotTables.PivotTable("PT").Name = "New";

        for (var i = 0; i < 2; i++)
        {
            using var saved = PackageEditor.Save(wb);
            AssertCaches(saved, ["a", "x", "pivot", "time"], ["a", "pivot", "a2", "x"]);
            CollectionAssert.AreEquivalent(isDeleted
                ? new[] { (sheetId, "PT"), (uint.MaxValue, "PT") }
                : new[] { (4u, "New"), (sheetId, "PT"), (4u, "New"), (uint.MaxValue, "PT") }, GetReferences(saved));
        }
    }

    private static void UseNameOfDeletedPivotTable(XLWorkbook wb)
    {
        var pivotTables = wb.Worksheet("Pivot").PivotTables;
        pivotTables.Delete("PT2");
        pivotTables.PivotTable("PT").Name = "PT2";
    }

    private static void ExchangeNames(XLWorkbook wb)
    {
        var pivotTables = wb.Worksheet("Pivot").PivotTables;
        var first = pivotTables.PivotTable("PT");
        var second = pivotTables.PivotTable("PT2");
        first.Name = "Free";
        second.Name = "PT";
        first.Name = "PT2";
    }

    private static List<(uint SheetId, string Name)> GetReferences(MemoryStream file)
    {
        using var document = SpreadsheetDocument.Open(file, false);
        var workbookPart = document.WorkbookPart!;
        return workbookPart.GetPartsOfType<SlicerCachePart>()
            .SelectMany(part => part.SlicerCacheDefinition!.Descendants<X14.SlicerCachePivotTable>())
            .Select(reference => (reference.TabId!.Value, reference.Name!.Value))
            .Concat(workbookPart.GetPartsOfType<TimeLineCachePart>()
                .SelectMany(part => part.TimelineCacheDefinition!.Descendants<X15.TimelineCachePivotTable>())
                .Select(reference => (reference.TabId!.Value, reference.Name!.Value)))
            .ToList();
    }

    [Test]
    [Issue("298")]
    public void Cache_without_a_pivot_table_in_the_file_stays()
    {
        using var file = CreateFile();
        using (var document = SpreadsheetDocument.Open(file, true))
            document.WorkbookPart!.GetPartsOfType<SlicerCachePart>().SelectMany(part => part.SlicerCacheDefinition!.Elements<X14.SlicerCachePivotTables>()).Single().Remove();

        using var wb = new XLWorkbook(file);
        wb.Worksheet("Pivot").PivotTables.Delete("PT");

        AssertCaches(PackageEditor.Save(wb), ["a", "x", "pivot"], ["a", "pivot", "a2", "x"]);
    }

    [Test]
    [Issue("298")]
    public void Load_ignores_a_reference_with_an_invalid_sheet_id()
    {
        using var file = CreateFile();
        using (var document = SpreadsheetDocument.Open(file, true))
        {
            var reference = document.WorkbookPart!.GetPartsOfType<SlicerCachePart>().SelectMany(part => part.SlicerCacheDefinition!.Descendants<X14.SlicerCachePivotTable>()).Single();
            reference.TabId = new UInt32Value { InnerText = "x" };
        }

        using var wb = new XLWorkbook(file);
        wb.Worksheet("Pivot").PivotTables.Delete("PT");

        AssertCaches(PackageEditor.Save(wb), ["a", "x", "pivot"], ["a", "pivot", "a2", "x"]);
    }

    /// <summary>
    /// Check the references of the slicer cache and the timeline cache to the pivot tables. Without a reference, the file must not
    /// have the caches and the shapes.
    /// </summary>
    private static void AssertPivotTables(MemoryStream file, string references)
    {
        AssertCaches(file, references.Length > 0 ? ["a", "x", "pivot", "time"] : ["a", "x"], references.Length > 0 ? ["a", "pivot", "a2", "x"] : ["a", "a2", "x"]);
        using var document = SpreadsheetDocument.Open(file, false);
        var workbookPart = document.WorkbookPart!;
        var sheets = workbookPart.Workbook!.Sheets!.Elements<Sheet>().ToDictionary(sheet => sheet.SheetId!.Value);
        var slicerReferences = workbookPart.GetPartsOfType<SlicerCachePart>()
            .SelectMany(part => part.SlicerCacheDefinition!.Descendants<X14.SlicerCachePivotTable>())
            .Select(reference => (Sheet: sheets[reference.TabId!.Value], Name: reference.Name!.Value));
        var timelineReferences = workbookPart.GetPartsOfType<TimeLineCachePart>()
            .SelectMany(part => part.TimelineCacheDefinition!.Descendants<X15.TimelineCachePivotTable>())
            .Select(reference => (Sheet: sheets[reference.TabId!.Value], Name: reference.Name!.Value));
        foreach (var cacheReferences in new[] { slicerReferences.ToList(), timelineReferences.ToList() })
        {
            CollectionAssert.AreEquivalent(references.Split(',', StringSplitOptions.RemoveEmptyEntries), cacheReferences.Select(reference => $"{reference.Sheet.Name}!{reference.Name}"));
            foreach (var (sheet, name) in cacheReferences)
            {
                // The slicer cache and the pivot cache have the same id.
                var pivotTablePart = ((WorksheetPart)workbookPart.GetPartById(sheet.Id!)).PivotTableParts.Single(part => part.PivotTableDefinition!.Name == name);
                var pivotCacheIds = pivotTablePart.PivotTableCacheDefinitionPart!.PivotCacheDefinition!.Descendants<X14.PivotCacheDefinition>().Select(definition => definition.PivotCacheId!.Value);
                CollectionAssert.AreEqual(new[] { PivotCacheId }, pivotCacheIds);
            }
        }

        var shapes = workbookPart.WorksheetParts.Select(part => part.DrawingsPart).OfType<DrawingsPart>().SelectMany(part => part.WorksheetDrawing!.Descendants<NonVisualDrawingProperties>()).Select(shape => shape.Name!.Value).Where(name => name.Length > 0);
        CollectionAssert.AreEquivalent(references.Length > 0 ? ["pivot", "time", "other"] : new[] { "other" }, shapes);
    }

    private const uint PivotCacheId = 77;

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
    /// <param name="hasTwoPivotTables">
    /// If <c>true</c>, the slicer and the timeline use two pivot tables on different sheets with the same cache.
    /// </param>
    /// <param name="hasOnePivotSheet">Are both pivot tables on the sheet <c>Pivot</c>?</param>
    /// <param name="references">The names of the pivot tables on the sheet <c>Pivot</c> that the slicer and the timeline use.</param>
    private static MemoryStream CreateFile(bool hasTwoPivotTables = false, bool hasOnePivotSheet = false, string references = "PT")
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
            var source = pivotSheet.Range("F1:G2");
            if (hasTwoPivotTables)
                source = source.CopyTo(wb.AddWorksheet("Source").Cell("A1"));

            var pivotTable = pivotSheet.PivotTables.Add("PT", pivotSheet.Cell("A1"), source);
            pivotTable.RowLabels.Add("p");
            if (hasTwoPivotTables)
            {
                var secondCell = hasOnePivotSheet ? pivotSheet.Cell("K1") : wb.AddWorksheet("Pivot2").Cell("A1");
                secondCell.Worksheet.PivotTables.Add("PT2", secondCell, pivotTable.PivotCache).RowLabels.Add("p");
            }

            wb.SaveAs(file, validate: true);
        }

        using (var document = SpreadsheetDocument.Open(file, true))
        {
            var workbookPart = document.WorkbookPart!;
            var workbook = workbookPart.Workbook!;
            workbook.DefinedNames ??= new DefinedNames();
            var pivotCacheId = workbook.PivotCaches!.Elements<PivotCache>().Single().CacheId!.Value;
            var pivotTables = references.Split(',').Select(name => (SheetId: GetSheetId("Pivot"), Name: name)).ToList();
            if (hasTwoPivotTables)
            {
                if (!hasOnePivotSheet)
                    pivotTables.Add((GetSheetId("Pivot2"), "PT2"));

                pivotCacheId = PivotCacheId;
                workbookPart.PivotTableCacheDefinitionParts.Single().PivotCacheDefinition!.AppendChild(new PivotCacheDefinitionExtensionList(
                    new PivotCacheDefinitionExtension(new X14.PivotCacheDefinition { PivotCacheId = PivotCacheId }) { Uri = "{725AE2AE-9491-48be-B2B4-4EB974FC3084}" }));
            }

            var tableCaches = new X15.SlicerCaches();
            foreach (var (name, table) in new[] { ("a", GetTable("T")), ("x", GetTable("U")) })
            {
                var tableCache = new X15.TableSlicerCache { TableId = table.Id, Column = table.TableColumns!.Elements<TableColumn>().First().Id };
                AddSlicerCache(tableCaches, name, new X14.SlicerCacheDefinitionExtensionList(
                    new SlicerCacheDefinitionExtension(tableCache) { Uri = "{2F2917AC-EB37-4324-AD4E-5DD8C200BD13}" }));
            }

            var pivotCaches = new X14.SlicerCaches();
            AddSlicerCache(pivotCaches, "pivot",
                new X14.SlicerCachePivotTables(pivotTables.Select(pivotTable => new X14.SlicerCachePivotTable { TabId = pivotTable.SheetId, Name = pivotTable.Name })),
                new X14.SlicerCacheData(new X14.TabularSlicerCache(
                    new X14.TabularSlicerCacheItems(new X14.TabularSlicerCacheItem { Atom = 0, IsSelected = true }) { Count = 1 }) { PivotCacheId = pivotCacheId }));

            var timelineCachePart = workbookPart.AddNewPart<TimeLineCachePart>();
            timelineCachePart.TimelineCacheDefinition = new X15.TimelineCacheDefinition(
                new X15.TimelineCachePivotTables(pivotTables.Select(pivotTable => new X15.TimelineCachePivotTable { TabId = pivotTable.SheetId, Name = pivotTable.Name })),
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
            if (hasTwoPivotTables)
                AddShapes("First");

            uint GetSheetId(string name) => workbook.Sheets!.Elements<Sheet>().Single(sheet => sheet.Name == name).SheetId!.Value;

            Table GetTable(string name) => workbookPart.WorksheetParts.SelectMany(part => part.TableDefinitionParts).Select(part => part.Table!).Single(table => table.Name == name);

            void AddSlicerCache(OpenXmlElement references, string name, params OpenXmlElement[] content)
            {
                var part = workbookPart.AddNewPart<SlicerCachePart>();
                part.SlicerCacheDefinition = new X14.SlicerCacheDefinition(content) { Name = "Cache_" + name, SourceName = name };
                references.AppendChild(new X14.SlicerCache { Id = workbookPart.GetIdOfPart(part) });
                workbook.DefinedNames.AppendChild(new DefinedName("#N/A") { Name = "Cache_" + name });
            }

            void AddShapes(string sheetName)
            {
                var worksheetPart = (WorksheetPart)workbookPart.GetPartById(workbook.Sheets!.Elements<Sheet>().Single(sheet => sheet.Name == sheetName).Id!);
                var drawingsPart = worksheetPart.AddNewPart<DrawingsPart>();
                var shapes = new[]
                {
                    GetAnchor("<mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\"><mc:Choice xmlns:a14=\"http://schemas.microsoft.com/office/drawing/2010/main\" Requires=\"a14\">" +
                              GetFrame(2, "pivot", "http://schemas.microsoft.com/office/drawing/2010/slicer", "slicer") + "</mc:Choice><mc:Fallback>" + GetShape(5, "") + "</mc:Fallback></mc:AlternateContent>"),
                    GetAnchor("<mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\"><mc:Choice xmlns:tsle=\"http://schemas.microsoft.com/office/drawing/2012/timeslicer\" Requires=\"tsle\">" +
                              GetFrame(3, "time", "http://schemas.microsoft.com/office/drawing/2012/timeslicer", "timeslicer") + "</mc:Choice><mc:Fallback>" + GetShape(6, "") + "</mc:Fallback></mc:AlternateContent>"),
                    GetAnchor(GetShape(4, "other"))
                };
                using (var stream = drawingsPart.GetStream(FileMode.Create))
                using (var writer = new StreamWriter(stream))
                {
                    writer.Write("<xdr:wsDr xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\">" + string.Concat(shapes) + "</xdr:wsDr>");
                }

                var worksheet = worksheetPart.Worksheet!;
                worksheet.InsertBefore(new Drawing { Id = worksheetPart.GetIdOfPart(drawingsPart) }, worksheet.Elements().FirstOrDefault(element => element is TableParts or WorksheetExtensionList));
            }

            static string GetAnchor(string shape)
            {
                return "<xdr:twoCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>" +
                       "<xdr:to><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>8</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>" + shape + "<xdr:clientData/></xdr:twoCellAnchor>";
            }

            static string GetShape(int id, string name)
            {
                return $"<xdr:sp macro=\"\" textlink=\"\"><xdr:nvSpPr><xdr:cNvPr id=\"{id}\" name=\"{name}\"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></xdr:spPr></xdr:sp>";
            }

            static string GetFrame(int id, string name, string uri, string element)
            {
                return $"<xdr:graphicFrame macro=\"\"><xdr:nvGraphicFramePr><xdr:cNvPr id=\"{id}\" name=\"{name}\"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>" +
                       "<xdr:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/></xdr:xfrm><a:graphic><a:graphicData uri=\"" + uri + "\">" +
                       $"<s:{element} xmlns:s=\"{uri}\" name=\"{name}\"/></a:graphicData></a:graphic></xdr:graphicFrame>";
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
