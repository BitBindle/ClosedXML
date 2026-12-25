using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using ClosedXML.Excel;
using ClosedXML.Excel.Exceptions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Validation;
using NUnit.Framework;
using X14 = DocumentFormat.OpenXml.Office2010.Excel;
using X15 = DocumentFormat.OpenXml.Office2013.Excel;

namespace ClosedXML.Tests.Excel.PivotTables;

/// <summary>
/// A pivot table without a worksheet, a slicer and a timeline can use a pivot cache. The workbook in memory has none of them, so
/// the save must keep the parts and the ids of these caches.
/// </summary>
[TestFixture]
public class PivotCacheWithoutWorksheetTests
{
    private const string AllUsers = "chart,olap,timeline,tabular";

    private static readonly TestCaseData[] Changes = new (string Name, Action<XLWorkbook> Change, string Users)[]
    {
        ("no change", _ => { }, AllUsers),
        ("delete of a pivot table", wb => wb.Worksheet("Pivot").PivotTables.Delete("PT"), AllUsers),
        ("delete of all sheets with a pivot table", wb =>
        {
            wb.Worksheet("Pivot").Delete();
            wb.Worksheet("Pivot2").Delete();
        }, AllUsers),
        ("delete of the sheet with the source", wb => wb.Worksheet("Source").Delete(), AllUsers),
        ("new pivot table", wb =>
        {
            var ws = wb.AddWorksheet("New");
            ws.PivotTables.Add("New", ws.Cell("A1"), ws.Cell("F1").InsertData(new object[] { new object[] { "p" }, new object[] { "k" } })).RowLabels.Add("p");
        }, AllUsers),
        ("delete of the sheet with the slicers", wb => wb.Worksheet("First").Delete(), "chart,olap"),
        ("delete of the other sheet with the slicer", wb => wb.Worksheet("Second").Delete(), AllUsers),
        ("delete of all sheets with slicers", wb =>
        {
            wb.Worksheet("First").Delete();
            wb.Worksheet("Second").Delete();
        }, "chart")
    }.Select(data => new TestCaseData(data.Change, data.Users).SetArgDisplayNames(data.Name)).ToArray();

    [TestCaseSource(nameof(Changes))]
    [Issue("314")]
    public void Save_keeps_the_caches_with_a_user(Action<XLWorkbook> change, string users)
    {
        using var file = CreateFile();
        var caches = ReadCaches(file).Where(cache => users.Split(',').Contains(cache.User)).ToList();
        using var wb = new XLWorkbook(file);
        change(wb);
        var pivotTableCount = wb.Worksheets.Sum(ws => ws.PivotTables.Count());

        using var saved = Save(wb);
        AssertCaches(saved, caches, pivotTableCount);
        using var savedAgain = Save(wb);
        AssertCaches(savedAgain, caches, pivotTableCount);
        using var loaded = new XLWorkbook(saved);
        using var savedAfterLoad = Save(loaded);
        AssertCaches(savedAfterLoad, caches, pivotTableCount);
    }

    [TestCaseSource(nameof(Changes))]
    [Issue("314")]
    public void Save_in_place_after_a_failed_save_keeps_the_caches(Action<XLWorkbook> change, string users)
    {
        foreach (var isFailedInPlace in new[] { true, false })
        {
            using var file = CreateFile();
            var caches = ReadCaches(file).Where(cache => users.Split(',').Contains(cache.User)).ToList();
            int pivotTableCount;
            using (var wb = new XLWorkbook(file))
            {
                change(wb);
                pivotTableCount = wb.Worksheets.Sum(ws => ws.PivotTables.Count());
                var failing = wb.AddWorksheet("Failing");
                failing.Position = 1;
                failing.Cell("A1").InsertData(new[] { "h", "1" });
                failing.Range("A1:A2").CreateTable();
                failing.Row(2).Delete();
                Assert.Throws<EmptyTableException>(() =>
                {
                    if (isFailedInPlace)
                        wb.Save(validate: false);
                    else
                        Save(wb).Dispose();
                });
                failing.Delete();

                wb.Save(validate: false);
                AssertCaches(file, caches, pivotTableCount);
                wb.Save(validate: false);
            }

            AssertCaches(file, caches, pivotTableCount);
        }
    }

    [Test]
    [Issue("314")]
    public void Pivot_table_on_a_worksheet_can_use_a_kept_cache()
    {
        using var file = CreateFile();
        var chart = ReadCaches(file).Single(cache => cache.User == "chart");
        using var wb = new XLWorkbook(file);
        var cache = wb.PivotCaches.Cast<XLPivotCache>().Single(pivotCache => pivotCache.WorkbookCacheRelId == chart.RelId);
        var ws = wb.AddWorksheet("New");
        ws.PivotTables.Add("New", ws.Cell("A1"), cache).RowLabels.Add("chart");

        for (var i = 0; i < 2; i++)
        {
            using var saved = Save(wb);
            using var document = SpreadsheetDocument.Open(saved, false);
            var workbookPart = document.WorkbookPart!;
            var entries = workbookPart.Workbook!.Descendants<PivotCache>().Where(entry => entry.Id == chart.RelId).ToList();
            CollectionAssert.AreEqual(new[] { chart.CacheId, chart.CacheId }, entries.Select(entry => entry.CacheId!.Value));
            var pivotTables = workbookPart.WorksheetParts.SelectMany(part => part.PivotTableParts).Concat(workbookPart.GetPartsOfType<PivotTablePart>())
                .Where(part => part.PivotTableCacheDefinitionPart == workbookPart.GetPartById(chart.RelId)).ToList();
            CollectionAssert.AreEqual(new[] { chart.CacheId, chart.CacheId }, pivotTables.Select(part => part.PivotTableDefinition!.CacheId!.Value));
        }
    }

    /// <summary>
    /// The pivot tables of two worksheets use two different caches. The list of the workbook and the lists in its extension list
    /// have the same id for different caches.
    /// </summary>
    [Test]
    [Issue("314")]
    public void Caches_of_worksheets_get_different_ids([Values("slicer", "extension lists", "workbook list")] string equalId)
    {
        using var file = CreateFile();
        using (var document = SpreadsheetDocument.Open(file, true))
        {
            var workbookPart = document.WorkbookPart!;
            UseCache(workbookPart, "PT2", "chart", 11);
            if (equalId == "extension lists")
            {
                UseCache(workbookPart, "PT", "olap", 12);
                GetEntry(workbookPart, "olap", "pivotCaches", isExtension: true).CacheId = 0;
            }
            else if (equalId == "workbook list")
            {
                GetEntry(workbookPart, "tabular", "pivotCaches", isExtension: false).CacheId = 0;
            }
            else
            {
                // A slicer uses the cache of the pivot table PT.
                SetPivotCacheId(workbookPart, "PT", 74);
                GetSlicerCache(workbookPart, "tabular").Descendants<X14.TabularSlicerCache>().Single().PivotCacheId = 74;
                GetEntry(workbookPart, "PT", "pivotCaches", isExtension: false).CacheId = 0;
                workbookPart.WorksheetParts.SelectMany(part => part.PivotTableParts).Single(part => part.PivotTableDefinition!.Name == "PT").PivotTableDefinition!.CacheId = 0;
            }
        }

        using var wb = new XLWorkbook(file);
        for (var i = 0; i < 3; i++)
        {
            using var saved = Save(wb);
            using var document = SpreadsheetDocument.Open(saved, false);
            var workbookPart = document.WorkbookPart!;
            var entries = workbookPart.Workbook!.PivotCaches!.Elements<PivotCache>().ToList();
            CollectionAssert.AllItemsAreUnique(entries.Select(entry => entry.CacheId!.Value));
            var pivotTables = workbookPart.WorksheetParts.SelectMany(part => part.PivotTableParts).ToList();
            Assert.AreEqual(2, pivotTables.Count);
            foreach (var pivotTable in pivotTables)
            {
                var entry = entries.Single(cache => cache.CacheId!.Value == pivotTable.PivotTableDefinition!.CacheId!.Value);
                Assert.AreEqual(pivotTable.PivotTableCacheDefinitionPart, workbookPart.GetPartById(entry.Id!));
            }

            Assert.AreEqual(0, workbookPart.GetPartsOfType<PivotTablePart>().Single().PivotTableDefinition!.CacheId!.Value);
            Assert.AreEqual(0, GetEntry(workbookPart, "chart", "pivotCaches", isExtension: true).CacheId!.Value);
            Assert.AreEqual(equalId == "extension lists" ? 0 : 1, GetEntry(workbookPart, "olap", "pivotCaches", isExtension: true).CacheId!.Value);
        }
    }

    [Test]
    [Issue("314")]
    public void Cache_can_have_two_relationships([Values("PT", "chart", "tabular")] string name, [Values] bool isSecondIdUsed, [Values] bool isDeleted)
    {
        using var file = CreateFile();
        string relId;
        string partUri;
        using (var document = SpreadsheetDocument.Open(file, true))
        {
            var workbookPart = document.WorkbookPart!;
            var entry = workbookPart.Workbook!.Descendants<PivotCache>().Single(cache => GetUser(workbookPart, cache) == name);
            relId = entry.Id!.Value!;
            partUri = workbookPart.GetPartById(relId).Uri.OriginalString;
            if (isSecondIdUsed)
                entry.Id = "rIdSecond";
        }

        PackageEditor.Edit(file, "xl/_rels/workbook.xml.rels", xml => xml.Replace("</Relationships>",
            $"<Relationship Id=\"rIdSecond\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition\" Target=\"{partUri}\"/></Relationships>"));
        var caches = ReadCaches(file);
        using var wb = new XLWorkbook(file);
        Assert.AreEqual(6, wb.PivotCaches.Count());
        if (isDeleted)
            wb.Worksheet("Pivot").PivotTables.Delete("PT");

        for (var i = 0; i < 2; i++)
        {
            using var saved = Save(wb);
            CollectionAssert.AreEquivalent(caches, ReadCaches(saved));
            using var document = SpreadsheetDocument.Open(saved, false);
            var workbookPart = document.WorkbookPart!;
            var ids = workbookPart.Parts.Where(part => part.OpenXmlPart is PivotTableCacheDefinitionPart).Select(part => part.RelationshipId).ToList();
            Assert.AreEqual(isDeleted && name == "PT", !ids.Contains(relId) && !ids.Contains("rIdSecond"));
            Assert.AreEqual(isDeleted ? 5 : 6, workbookPart.Workbook!.Descendants<PivotCache>().Select(cache => GetUser(workbookPart, cache)).Distinct().Count());
        }
    }

    /// <summary>
    /// The only entry of a cache with two users is in the list of the slicers.
    /// </summary>
    [Test]
    [Issue("314")]
    public void Entry_of_a_deleted_slicer_stays_for_a_different_user([Values("chart", "timeline")] string name)
    {
        using var file = CreateFile();
        using (var document = SpreadsheetDocument.Open(file, true))
        {
            var workbookPart = document.WorkbookPart!;
            var entry = workbookPart.Workbook!.Descendants<PivotCache>().Single(cache => GetUser(workbookPart, cache) == name);
            entry.Ancestors<WorkbookExtension>().Single().Remove();
            entry.Remove();
            workbookPart.Workbook.Descendants<X14.PivotCaches>().Single().AppendChild(entry);
            if (name == "chart")
                SetPivotCacheId(workbookPart, "chart", 72);

            GetSlicerCache(workbookPart, "olap2").Descendants<X14.OlapSlicerCache>().Single().PivotCacheId = 72;
        }

        var caches = ReadCaches(file).Where(cache => cache.User != (name == "chart" ? "timeline" : "")).ToList();
        using var wb = new XLWorkbook(file);
        wb.Worksheet("Second").Delete();
        if (name == "chart")
        {
            // The timeline must not keep the entry.
            wb.Worksheet("First").Delete();
            caches.RemoveAll(cache => cache.User != "chart");
        }

        using var saved = Save(wb);

        CollectionAssert.AreEquivalent(caches, ReadCaches(saved));
    }

    [Test]
    [Issue("314")]
    public void Entry_of_a_deleted_slicer_goes_if_a_different_list_has_the_cache()
    {
        using var file = CreateFile();
        using (var document = SpreadsheetDocument.Open(file, true))
        {
            var workbookPart = document.WorkbookPart!;
            var entry = workbookPart.Workbook!.Descendants<PivotCache>().Single(cache => GetUser(workbookPart, cache) == "timeline");
            workbookPart.Workbook.Descendants<X14.PivotCaches>().Single().AppendChild(entry.CloneNode(true));
            GetSlicerCache(workbookPart, "olap2").Descendants<X14.OlapSlicerCache>().Single().PivotCacheId = 72;
        }

        using var wb = new XLWorkbook(file);
        wb.Worksheet("Second").Delete();
        using var saved = Save(wb);

        using var savedDocument = SpreadsheetDocument.Open(saved, false);
        var savedPart = savedDocument.WorkbookPart!;
        var list = savedPart.Workbook!.Descendants<PivotCache>().Single(cache => GetUser(savedPart, cache) == "timeline").Parent;
        Assert.IsInstanceOf<X15.TimelineCachePivotCaches>(list);
    }

    [Test]
    [Issue("314")]
    public void Source_of_a_kept_cache_follows_its_range()
    {
        using var file = CreateFile();
        using (var document = SpreadsheetDocument.Open(file, true))
        {
            var workbookPart = document.WorkbookPart!;
            SetSource("olap", new CacheSource(new WorksheetSource { Name = "SourceTable" }) { Type = SourceValues.Worksheet });
            SetSource("timeline", new CacheSource(new Consolidation(new RangeSets(
                new RangeSet { Reference = "A1:B2", Sheet = "Source" },
                new RangeSet { Name = "SourceTable" },
                new RangeSet { Reference = "A1:B2", Sheet = "First" }))) { Type = SourceValues.Consolidation });

            void SetSource(string user, CacheSource source)
            {
                var entry = workbookPart.Workbook!.Descendants<PivotCache>().Single(cache => GetUser(workbookPart, cache) == user);
                ((PivotTableCacheDefinitionPart)workbookPart.GetPartById(entry.Id!)).PivotCacheDefinition!.CacheSource = source;
            }
        }

        using var wb = new XLWorkbook(file);
        wb.Worksheet("Source").Range("BZ1:CA2").CreateTable("SourceTable");
        using var source = Save(wb);
        var caches = ReadCaches(source);
        wb.Worksheet("Source").Row(1).InsertRowsAbove(2);
        wb.Worksheet("Source").Table("SourceTable").Name = "NewTable";
        wb.Worksheet("Source").Name = "New name";
        var expected = caches.Select(cache => cache with
        {
            Definition = Regex
                .Replace(cache.Definition, "ref=\"([A-Z]+)1:([A-Z]+)2\" sheet=\"Source\"", "ref=\"${1}3:${2}4\" sheet=\"New name\"")
                .Replace("\"SourceTable\"", "\"NewTable\"")
        }).ToList();
        Assert.AreEqual(4, expected.Except(caches).Count());

        for (var i = 0; i < 2; i++)
        {
            using var saved = Save(wb);
            CollectionAssert.AreEquivalent(expected, ReadCaches(saved));
        }
    }

    /// <summary>
    /// Let a pivot table of a worksheet use the cache of a different user.
    /// </summary>
    private static void UseCache(WorkbookPart workbookPart, string pivotTableName, string user, uint cacheId)
    {
        var workbook = workbookPart.Workbook!;
        var pivotTable = workbookPart.WorksheetParts.SelectMany(part => part.PivotTableParts).Single(part => part.PivotTableDefinition!.Name == pivotTableName);
        var oldCachePart = pivotTable.PivotTableCacheDefinitionPart!;
        var relId = GetEntry(workbookPart, user, "pivotCaches", isExtension: true).Id!.Value!;
        GetEntry(workbookPart, pivotTableName, "pivotCaches", isExtension: false).Remove();
        workbook.PivotCaches!.AppendChild(new PivotCache { Id = relId, CacheId = cacheId });
        pivotTable.DeletePart(oldCachePart);
        workbookPart.DeletePart(oldCachePart);
        pivotTable.CreateRelationshipToPart(workbookPart.GetPartById(relId), "rIdCache");
        pivotTable.PivotTableDefinition!.CacheId = cacheId;
    }

    private static void SetPivotCacheId(WorkbookPart workbookPart, string user, uint pivotCacheId)
    {
        var entry = workbookPart.Workbook!.Descendants<PivotCache>().First(cache => GetUser(workbookPart, cache) == user);
        ((PivotTableCacheDefinitionPart)workbookPart.GetPartById(entry.Id!)).PivotCacheDefinition!.AppendChild(new PivotCacheDefinitionExtensionList(
            new PivotCacheDefinitionExtension(new X14.PivotCacheDefinition { PivotCacheId = pivotCacheId }) { Uri = "{725AE2AE-9491-48be-B2B4-4EB974FC3084}" }));
    }

    private static X14.SlicerCacheDefinition GetSlicerCache(WorkbookPart workbookPart, string name)
    {
        return workbookPart.GetPartsOfType<SlicerCachePart>().Select(part => part.SlicerCacheDefinition!).Single(cache => cache.Name == "Cache_" + name);
    }

    private static PivotCache GetEntry(WorkbookPart workbookPart, string user, string list, bool isExtension)
    {
        return workbookPart.Workbook!.Descendants<PivotCache>()
            .Single(entry => entry.Parent!.LocalName == list && entry.Ancestors<WorkbookExtension>().Any() == isExtension && GetUser(workbookPart, entry) == user);
    }

    /// <summary>
    /// The name of the first field of a cache is its user.
    /// </summary>
    private static string GetUser(WorkbookPart workbookPart, PivotCache entry)
    {
        return ((PivotTableCacheDefinitionPart)workbookPart.GetPartById(entry.Id!)).PivotCacheDefinition!.CacheFields!.Elements<CacheField>().First().Name!.Value!;
    }

    private static MemoryStream Save(XLWorkbook wb) => PackageEditor.Save(wb, validate: false);

    private static void AssertCaches(MemoryStream file, IReadOnlyList<Cache> caches, int pivotTableCount)
    {
        CollectionAssert.AreEquivalent(caches, ReadCaches(file));
        using var document = SpreadsheetDocument.Open(file, false);
        var workbookPart = document.WorkbookPart!;
        var workbook = workbookPart.Workbook!;
        var entries = workbook.Descendants<PivotCache>().ToList();
        CollectionAssert.AllItemsAreUnique(entries.Select(entry => entry.CacheId!.Value));
        CollectionAssert.AreEquivalent(entries.Select(entry => entry.Id!.Value), workbookPart.PivotTableCacheDefinitionParts.Select(part => workbookPart.GetIdOfPart(part)));
        Assert.IsTrue(workbook.Descendants<WorkbookExtension>().All(extension => extension.FirstChild!.HasChildren));

        // Each pivot table of a worksheet has its own cache in this file.
        var pivotTables = workbookPart.WorksheetParts.SelectMany(part => part.PivotTableParts).ToList();
        Assert.AreEqual(pivotTableCount, pivotTables.Count);
        Assert.AreEqual(caches.Count + pivotTableCount, entries.Count);
        foreach (var pivotTable in pivotTables)
        {
            var entry = workbook.PivotCaches!.Elements<PivotCache>().Single(cache => cache.CacheId!.Value == pivotTable.PivotTableDefinition!.CacheId!.Value);
            Assert.AreEqual(pivotTable.PivotTableCacheDefinitionPart, workbookPart.GetPartById(entry.Id!));
            Assert.Greater(pivotTable.PivotTableCacheDefinitionPart!.PivotCacheDefinition!.CacheFields!.ChildElements.Count, 0);
        }

        // The validator does not know the pivot tables without a worksheet of the specification.
        var errors = new OpenXmlValidator(FileFormatVersions.Office2013).Validate(document).Where(error => !error.Description.Contains("cannot have a relationship that targets part 'PivotTablePart"));
        CollectionAssert.IsEmpty(errors.Select(error => error.Path?.XPath + ": " + error.Description));
    }

    private sealed record Cache(string User, string RelId, uint CacheId, string List, string Definition, string Records, string PivotTable);

    /// <summary>
    /// Read the caches with a user outside of the worksheets.
    /// </summary>
    private static List<Cache> ReadCaches(MemoryStream file)
    {
        file.Position = 0;
        using var document = SpreadsheetDocument.Open(file, false);
        var workbookPart = document.WorkbookPart!;
        return workbookPart.Workbook!.Descendants<PivotCache>()
            .Select(entry => (Entry: entry, Part: (PivotTableCacheDefinitionPart)workbookPart.GetPartById(entry.Id!)))
            .Select(cache => (cache.Entry, cache.Part, User: GetUser(workbookPart, cache.Entry)))
            .Where(cache => AllUsers.Split(',').Contains(cache.User))
            .Select(cache => new Cache(
                cache.User,
                cache.Entry.Id!.Value!,
                cache.Entry.CacheId!.Value,
                cache.Entry.Parent!.NamespaceUri + cache.Entry.Parent.LocalName,
                cache.Part.PivotCacheDefinition!.OuterXml,
                cache.Part.PivotTableCacheRecordsPart!.PivotCacheRecords!.OuterXml,
                string.Concat(workbookPart.GetPartsOfType<PivotTablePart>().Where(part => part.PivotTableCacheDefinitionPart == cache.Part).Select(part => part.PivotTableDefinition!.OuterXml))))
            .ToList();
    }

    /// <summary>
    /// Creates a file with two pivot tables on worksheets and these caches:
    /// <list type="bullet">
    ///   <item><c>chart</c>: a pivot table without a worksheet.</item>
    ///   <item><c>olap</c>: the slicer cache <c>olap</c> with a slicer on <c>First</c>, and <c>olap2</c> with a slicer on
    ///     <c>Second</c>.</item>
    ///   <item><c>timeline</c>: a timeline on <c>First</c>.</item>
    ///   <item><c>tabular</c>: a slicer on <c>First</c> that has no pivot table.</item>
    /// </list>
    /// </summary>
    private static MemoryStream CreateFile()
    {
        var file = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            wb.AddWorksheet("First");
            wb.AddWorksheet("Second");
            var source = wb.AddWorksheet("Source");
            var column = 1;
            foreach (var (name, sheet) in new[] { ("PT", "Pivot"), ("chart", "Users"), ("olap", "Users"), ("PT2", "Pivot2"), ("timeline", "Users"), ("tabular", "Users") })
            {
                var ws = wb.Worksheets.Contains(sheet) ? wb.Worksheet(sheet) : wb.AddWorksheet(sheet);
                var range = source.Cell(1, column).InsertData(new object[] { new object[] { name, "value" }, new object[] { "k", column } });
                ws.PivotTables.Add(name, ws.Cell(1, column), range).RowLabels.Add(name);
                column += 10;
            }

            wb.SaveAs(file, validate: true);
        }

        // The SDK reads a relationship from the workbook part to a pivot table part, but it can't add one.
        const string chartRelId = "rIdChart";
        string chartPart;
        using (var document = SpreadsheetDocument.Open(file, false))
            chartPart = document.WorkbookPart!.WorksheetParts.SelectMany(part => part.PivotTableParts).Single(part => part.PivotTableDefinition!.Name == "chart").Uri.OriginalString;

        PackageEditor.Edit(file, "xl/_rels/workbook.xml.rels", xml => xml.Replace("</Relationships>",
            $"<Relationship Id=\"{chartRelId}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable\" Target=\"{chartPart}\"/></Relationships>"));

        using (var document = SpreadsheetDocument.Open(file, true))
        {
            var workbookPart = document.WorkbookPart!;
            var workbook = workbookPart.Workbook!;
            var usersSheet = workbook.Sheets!.Elements<Sheet>().Single(sheet => sheet.Name == "Users");
            var usersPart = (WorksheetPart)workbookPart.GetPartById(usersSheet.Id!);
            var pivotTables = usersPart.PivotTableParts.ToDictionary(part => part.PivotTableDefinition!.Name!.Value!);
            var entries = pivotTables.ToDictionary(pair => pair.Key, pair =>
            {
                var relId = workbookPart.GetIdOfPart(pair.Value.PivotTableCacheDefinitionPart!);
                return workbook.PivotCaches!.Elements<PivotCache>().Single(entry => entry.Id == relId);
            });

            // The ids of the kept caches are not at the end, so a new number for the other caches must skip them.
            foreach (var entry in workbook.PivotCaches!.Elements<PivotCache>().Except(entries.Values))
                entry.CacheId = entry.CacheId!.Value + 20;

            foreach (var part in workbookPart.WorksheetParts.Where(part => part != usersPart).SelectMany(part => part.PivotTableParts))
                part.PivotTableDefinition!.CacheId = part.PivotTableDefinition.CacheId!.Value + 20;

            SetCacheId("chart", 0);
            SetCacheId("olap", 1);
            SetCacheId("timeline", 3);
            SetCacheId("tabular", 4);
            AddPivotCacheId("olap", 71, new X14.PivotCacheDefinition { PivotCacheId = 71, SlicerData = true }, "{725AE2AE-9491-48be-B2B4-4EB974FC3084}");
            AddPivotCacheId("timeline", 72, new X14.PivotCacheDefinition { PivotCacheId = 72 }, "{725AE2AE-9491-48be-B2B4-4EB974FC3084}");
            AddPivotCacheId("tabular", 73, new X14.PivotCacheDefinition { PivotCacheId = 73 }, "{725AE2AE-9491-48be-B2B4-4EB974FC3084}");

            foreach (var pivotTable in pivotTables.Values)
                usersPart.DeletePart(pivotTable);

            usersSheet.Remove();
            workbookPart.DeletePart(usersPart);

            var extensions = new WorkbookExtensionList();
            AddExtension("{876F7934-8845-4945-9796-88D515C7AA90}", new X14.PivotCaches(Move("olap")));
            AddExtension("{841E416B-1EF1-43b6-AB56-02D37102CBD5}", new X15.PivotCaches(Move("chart")));
            AddExtension("{983426D0-5260-488c-9760-48F4B6AC55F4}", new X15.PivotTableReferences(new X15.PivotTableReference { Id = chartRelId }));
            AddExtension("{A2CB5862-8E78-49c6-8D9D-AF26E26ADB89}", new X15.TimelineCachePivotCaches(Move("timeline")));
            AddExtension("{BBE1A952-AA13-448E-AADC-164F8A28A991}", new X14.SlicerCaches(
                AddSlicerCache("olap", new X14.SlicerCacheData(CreateOlapSlicerCache())),
                AddSlicerCache("olap2", new X14.SlicerCacheData(CreateOlapSlicerCache())),
                AddSlicerCache("tabular", new X14.SlicerCacheData(new X14.TabularSlicerCache(new X14.TabularSlicerCacheItems(new X14.TabularSlicerCacheItem { Atom = 0U, IsSelected = true }) { Count = 1 }) { PivotCacheId = 73 }))));
            var timelineCachePart = workbookPart.AddNewPart<TimeLineCachePart>();
            timelineCachePart.TimelineCacheDefinition = new X15.TimelineCacheDefinition(
                new X15.TimelineState(new X15.SelectionTimelineRange { StartDate = new DateTime(2024, 1, 1), EndDate = new DateTime(2024, 2, 1) }, new X15.BoundsTimelineRange { StartDate = new DateTime(2024, 1, 1), EndDate = new DateTime(2025, 1, 1) })
                { MinimalRefreshVersion = 6, LastRefreshVersion = 6, PivotCacheId = 72, FilterType = PivotFilterValues.Unknown }) { Name = "Cache_timeline", SourceName = "timeline" };
            AddExtension("{D0CA8CA8-9F24-4464-BF8E-62219DCF47F9}", new X15.TimelineCacheReferences(new X15.TimelineCacheReference { Id = workbookPart.GetIdOfPart(timelineCachePart) }));
            workbook.AppendChild(extensions);

            AddSlicers("First", ["olap", "tabular"], "timeline");
            AddSlicers("Second", ["olap2"]);

            void SetCacheId(string name, uint cacheId)
            {
                entries[name].CacheId = cacheId;
                pivotTables[name].PivotTableDefinition!.CacheId = cacheId;
            }

            void AddPivotCacheId(string name, uint pivotCacheId, X14.PivotCacheDefinition definition, string uri)
            {
                definition.PivotCacheId = pivotCacheId;
                pivotTables[name].PivotTableCacheDefinitionPart!.PivotCacheDefinition!.AppendChild(new PivotCacheDefinitionExtensionList(new PivotCacheDefinitionExtension(definition) { Uri = uri }));
            }

            PivotCache Move(string name)
            {
                entries[name].Remove();
                return entries[name];
            }

            void AddExtension(string uri, OpenXmlElement element) => extensions.AppendChild(new WorkbookExtension(element) { Uri = uri });

            X14.SlicerCache AddSlicerCache(string name, X14.SlicerCacheData data)
            {
                var part = workbookPart.AddNewPart<SlicerCachePart>();
                part.SlicerCacheDefinition = new X14.SlicerCacheDefinition(data) { Name = "Cache_" + name, SourceName = name };
                return new X14.SlicerCache { Id = workbookPart.GetIdOfPart(part) };
            }

            void AddSlicers(string sheetName, string[] slicers, string timeline = null)
            {
                var worksheetPart = (WorksheetPart)workbookPart.GetPartById(workbook.Sheets!.Elements<Sheet>().Single(sheet => sheet.Name == sheetName).Id!);
                var slicersPart = worksheetPart.AddNewPart<SlicersPart>();
                slicersPart.Slicers = new X14.Slicers(slicers.Select(slicer => new X14.Slicer { Name = slicer, Cache = "Cache_" + slicer, RowHeight = 241300 }));
                var extensionList = new WorksheetExtensionList(
                    new WorksheetExtension(new X14.SlicerList(new X14.SlicerRef { Id = worksheetPart.GetIdOfPart(slicersPart) })) { Uri = "{3A4CF648-6AED-40f4-86FF-DC5316D8AED3}" });
                if (timeline is not null)
                {
                    var timelinePart = worksheetPart.AddNewPart<TimeLinePart>();
                    timelinePart.Timelines = new X15.Timelines(new X15.Timeline { Name = timeline, Cache = "Cache_" + timeline, Caption = timeline, Level = 2, SelectionLevel = 2 });
                    extensionList.AppendChild(new WorksheetExtension(
                        new X15.TimelineReferences(new X15.TimelineReference { Id = worksheetPart.GetIdOfPart(timelinePart) })) { Uri = "{7E03D99C-DC04-49d9-9315-930204A7B6E9}" });
                }

                worksheetPart.Worksheet!.AppendChild(extensionList);
            }

            static X14.OlapSlicerCache CreateOlapSlicerCache()
            {
                return new X14.OlapSlicerCache(
                    new X14.OlapSlicerCacheLevelsData(new X14.OlapSlicerCacheLevelData { UniqueName = "[T].[F].[(All)]", SourceCaption = "(All)", Count = 0 }) { Count = 1 },
                    new X14.OlapSlicerCacheSelections(new X14.OlapSlicerCacheSelection { Name = "[T].[F].[All]" }) { Count = 1 }) { PivotCacheId = 71 };
            }
        }

        file.Position = 0;
        return file;
    }
}
