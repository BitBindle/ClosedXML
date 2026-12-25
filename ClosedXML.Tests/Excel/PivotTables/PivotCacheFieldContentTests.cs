using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Xml.Linq;
using ClosedXML.Excel;
using ClosedXML.Excel.Exceptions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using NUnit.Framework;
using X14 = DocumentFormat.OpenXml.Office2010.Excel;
using X15 = DocumentFormat.OpenXml.Office2013.Excel;

namespace ClosedXML.Tests.Excel.PivotTables;

/// <summary>
/// The definition of a pivot cache can have content that ClosedXML does not use. A save must keep it, and a number format id must
/// follow its format, because the save writes new ids.
/// </summary>
[TestFixture]
public class PivotCacheFieldContentTests
{
    private static readonly XNamespace Main = PackageEditor.Main;

    private static readonly TestCaseData[] Changes = new (string Name, Action<XLWorkbook> Change)[]
    {
        ("no change", _ => { }),
        ("new number formats", wb =>
        {
            // The save gives the first ids to these formats or removes the ids of the old formats.
            wb.Worksheet("Data").Cell("Z1").Style.NumberFormat.Format = "0.0000000";
            wb.Worksheet("Data").Cell("Z2").Clear();
        }),
        ("delete of one pivot table", wb => wb.Worksheet("P1").PivotTables.Delete("PT1")),
    }.Select(data => new TestCaseData(data.Change).SetArgDisplayNames(data.Name)).ToArray();

    [TestCaseSource(nameof(Changes))]
    [Issue("318")]
    public void Save_keeps_the_content_of_the_fields(Action<XLWorkbook> change)
    {
        using var file = CreateFile();
        var fields = ReadFields(file).Single();
        using var wb = new XLWorkbook(file);
        change(wb);

        for (var i = 0; i < 2; i++)
        {
            using var saved = PackageEditor.Save(wb);
            CollectionAssert.AreEqual(fields, ReadFields(saved).Single());
            using var loaded = new XLWorkbook(saved);
            using var savedAfterLoad = PackageEditor.Save(loaded);
            CollectionAssert.AreEqual(fields, ReadFields(savedAfterLoad).Single());
        }
    }

    [Test]
    [Issue("318")]
    public void Save_after_a_failed_save_keeps_the_content_of_the_fields([Values] bool isFailedInPlace)
    {
        using var file = CreateFile();
        var fields = ReadFields(file).Single();
        using var wb = new XLWorkbook(file);
        wb.Worksheet("Data").Cell("Z2").Clear();
        var failing = wb.AddWorksheet("Failing");
        failing.Cell("A1").InsertData(new[] { "h", "1" });
        failing.Range("A1:A2").CreateTable();
        failing.Row(2).Delete();
        Assert.Throws<EmptyTableException>(() =>
        {
            if (isFailedInPlace)
                wb.Save();
            else
                PackageEditor.Save(wb).Dispose();
        });
        failing.Delete();

        wb.Save(validate: true);

        CollectionAssert.AreEqual(fields, ReadFields(file).Single());
        wb.Save(validate: true);
        CollectionAssert.AreEqual(fields, ReadFields(file).Single());
    }

    [Test]
    [Issue("318")]
    public void Copy_of_a_sheet_keeps_the_content_of_the_fields([Values] bool isSameWorkbook)
    {
        using var file = CreateFile();
        var fields = ReadFields(file).Single();
        using var wb = new XLWorkbook(file);
        using var other = new XLWorkbook();
        other.AddWorksheet("Other").Cell("A1").SetValue(1).Style.NumberFormat.Format = "0.0000000";
        wb.Worksheet("P1").CopyTo(isSameWorkbook ? wb : other, "Copy");

        for (var i = 0; i < 2; i++)
        {
            using var saved = PackageEditor.Save(isSameWorkbook ? wb : other);
            CollectionAssert.AreEqual(fields, ReadFields(saved).Single());
        }
    }

    /// <summary>
    /// The refresh reads the values of the cells. A field with the same name keeps only its number format and its caption, because
    /// the other content describes the old source.
    /// </summary>
    [Test]
    [Issue("318")]
    public void Refresh_keeps_the_number_format_and_the_caption()
    {
        using var file = CreateFile();
        using var wb = new XLWorkbook(file);
        var ws = wb.Worksheet("Data");
        ws.Cell("A4").InsertData(new object[] { new object[] { "new", 3, new DateTime(2024, 5, 1), "z" } });
        ws.Cell("D1").Value = "Renamed";
        var cache = (XLPivotCache)wb.PivotCaches.Single();
        cache.Source = new XLPivotSourceReference(new SheetArea("Data", ClosedXML.Excel.Area.Parse("A1:D4")));

        cache.Refresh();

        using var saved = PackageEditor.Save(wb);
        var fields = ReadFields(saved).Single().Select(XElement.Parse).ToList();
        CollectionAssert.AreEqual(new[]
        {
            "caption=Caption name=Text numFmtId=57",
            "name=Number numFmtId=0.0\"x\"",
            "name=Date numFmtId=yyyy/mm",
            "name=Renamed"
        }, fields.Select(field => string.Join(" ", field.Attributes().Where(attribute => !attribute.IsNamespaceDeclaration).Select(attribute => $"{attribute.Name.LocalName}={attribute.Value}").Order())));
        Assert.IsTrue(fields.All(field => field.Elements().Single().Name == Main + "sharedItems"));
        Assert.IsFalse(fields.SelectMany(field => field.Descendants()).Any(item => item.Attribute("u") is not null));

        var definition = PackageEditor.Read(saved, GetCachePaths(saved).Single());
        Assert.AreEqual("3", definition.Attribute("recordCount")!.Value);
        Assert.AreEqual("4", definition.Element(Main + "cacheFields")!.Attribute("count")!.Value);
    }

    [Test]
    [Issue("318")]
    public void Refresh_without_records_does_not_keep_the_record_count()
    {
        using var file = CreateFile();
        using var wb = new XLWorkbook(file);
        wb.Worksheet("Data").Rows(2, 3).Delete();

        wb.PivotCaches.Single().Refresh();

        using var saved = PackageEditor.Save(wb);
        Assert.AreEqual("0", PackageEditor.Read(saved, GetCachePaths(saved).Single()).Attribute("recordCount")!.Value);
    }

    [Test]
    [Issue("318")]
    public void Refresh_does_not_add_an_empty_caption()
    {
        using var source = CreateFile();
        using var file = PackageEditor.Edit(source, GetCachePaths(source).Single(), definition => definition.Replace(" caption=\"Caption\"", string.Empty));
        using var wb = new XLWorkbook(file);

        wb.PivotCaches.Single().Refresh();

        using var saved = PackageEditor.Save(wb);
        var field = XElement.Parse(ReadFields(saved).Single()[0]);
        Assert.AreEqual("57", field.Attribute("numFmtId")!.Value);
        Assert.IsNull(field.Attribute("caption"));
    }

    /// <summary>
    /// Something outside of the worksheets uses the cache, so its part stays without a pivot table.
    /// </summary>
    [Test]
    [Issue("318")]
    public void Kept_cache_without_a_pivot_table_has_the_new_ids_of_its_formats()
    {
        using var file = CreateFile();
        using (var document = SpreadsheetDocument.Open(file, true))
        {
            var workbook = document.WorkbookPart!.Workbook!;
            workbook.AppendChild(new WorkbookExtensionList(new WorkbookExtension(
                new X15.PivotCaches(workbook.PivotCaches!.Elements<PivotCache>().Single().CloneNode(true))) { Uri = "{841E416B-1EF1-43b6-AB56-02D37102CBD5}" }));
        }

        var fields = ReadFields(file).Single();
        using var wb = new XLWorkbook(file);
        wb.Worksheet("P1").Delete();
        wb.Worksheet("P2").Delete();
        wb.Worksheet("Data").Cell("Z2").Clear();

        for (var i = 0; i < 2; i++)
        {
            using var saved = PackageEditor.Save(wb);
            CollectionAssert.AreEqual(fields, ReadFields(saved).Single());
        }
    }

    /// <summary>
    /// An id from 164 is for a format in the styles. The save can give such an id to a different format.
    /// </summary>
    [Test]
    [Issue("318")]
    public void Save_removes_a_user_format_id_without_a_format([Values] bool isKeptCache)
    {
        using var file = CreateFile();
        using (var document = SpreadsheetDocument.Open(file, true))
        {
            var workbookPart = document.WorkbookPart!;
            var definition = workbookPart.GetPartsOfType<PivotTableCacheDefinitionPart>().Single().PivotCacheDefinition!;
            definition.CacheFields!.Elements<CacheField>().Last().NumberFormatId = 165;
            if (isKeptCache)
            {
                workbookPart.Workbook!.AppendChild(new WorkbookExtensionList(new WorkbookExtension(
                    new X15.PivotCaches(workbookPart.Workbook.PivotCaches!.Elements<PivotCache>().Single().CloneNode(true))) { Uri = "{841E416B-1EF1-43b6-AB56-02D37102CBD5}" }));
            }
        }

        using var wb = new XLWorkbook(file);
        if (isKeptCache)
        {
            wb.Worksheet("P1").Delete();
            wb.Worksheet("P2").Delete();
        }

        using var saved = PackageEditor.Save(wb);

        Assert.IsNull(XElement.Parse(ReadFields(saved).Single().Last()).Attribute("numFmtId"));
    }

    [Test]
    [Issue("318")]
    public void Save_keeps_the_content_of_the_definition()
    {
        using var file = CreateFile();
        using (var document = SpreadsheetDocument.Open(file, true))
        {
            var definition = document.WorkbookPart!.GetPartsOfType<PivotTableCacheDefinitionPart>().Single().PivotCacheDefinition!;
            definition.RefreshedBy = "User";
            definition.RefreshedDate = 45000.5;
            definition.BackgroundQuery = true;
            definition.EnableRefresh = false;
            definition.OptimizeMemory = true;
            definition.UpgradeOnRefresh = true;
            definition.SupportSubquery = true;
            definition.SupportAdvancedDrill = true;
            definition.MissingItemsLimit = 100;
            definition.CacheSource = new CacheSource(new CacheSourceExtensionList(new CacheSourceExtension(new X14.SourceConnection { Name = "ThisWorkbookDataModel" }) { Uri = "{F057638F-6D5F-4e77-A914-E7F072B9BCA8}" }))
            {
                Type = SourceValues.External,
                ConnectionId = 1,
            };
            definition.InsertAfter(new CacheHierarchies(new CacheHierarchy { UniqueName = "[H]", Caption = "H", Count = 0 }), definition.CacheFields);
            definition.AppendChild(new PivotCacheDefinitionExtensionList(new PivotCacheDefinitionExtension(new X14.PivotCacheDefinition { PivotCacheId = 7 }) { Uri = "{725AE2AE-9491-48be-B2B4-4EB974FC3084}" }));
        }

        var expected = ReadDefinition(file);
        using var wb = new XLWorkbook(file);

        for (var i = 0; i < 2; i++)
        {
            // The file has no part for the connection.
            using var saved = PackageEditor.Save(wb, validate: false);
            Assert.AreEqual(expected, ReadDefinition(saved));
        }

        static string ReadDefinition(MemoryStream stream)
        {
            var definition = PackageEditor.Read(stream, GetCachePaths(stream).Single());
            definition.Element(Main + "cacheFields")!.Remove();
            definition.DescendantsAndSelf().Attributes().Where(attribute => attribute.IsNamespaceDeclaration).Remove();
            return definition.ToString();
        }
    }

    [Test]
    public void Items_to_retain_can_change_back_to_automatic([Values(XLItemsToRetain.None, XLItemsToRetain.Max)] XLItemsToRetain first)
    {
        using var file = CreateFile();
        using var wb = new XLWorkbook(file);
        var cache = wb.PivotCaches.Single();
        cache.ItemsToRetainPerField = first;
        wb.Save();
        cache.ItemsToRetainPerField = XLItemsToRetain.Automatic;
        wb.Save();

        using var loaded = new XLWorkbook(file);
        Assert.AreEqual(XLItemsToRetain.Automatic, loaded.PivotCaches.Single().ItemsToRetainPerField);
    }

    [Test]
    public void Data_field_can_have_a_format_that_no_cell_has()
    {
        using var file = CreateFile();
        using var wb = new XLWorkbook(file);
        wb.Worksheet("P1").PivotTables.Single().Values.Single().NumberFormat.Format = "0.0\"y\"";

        using var saved = PackageEditor.Save(wb);

        using var loaded = new XLWorkbook(saved);
        Assert.AreEqual("0.0\"y\"", loaded.Worksheet("P1").PivotTables.Single().Values.Single().NumberFormat.Format);
    }

    /// <summary>
    /// Excel has formats that depend on the language of the user, for example 57. The save must keep their ids. The save can give an
    /// id from 164 to a different format, so such an id goes.
    /// </summary>
    [Test]
    [Issue("321")]
    public void Pivot_table_can_have_a_format_id_that_the_styles_do_not_have()
    {
        using var file = CreateFile();
        using (var document = SpreadsheetDocument.Open(file, true))
        {
            var pivotTable = document.WorkbookPart!.WorksheetParts.SelectMany(part => part.PivotTableParts).First().PivotTableDefinition!;
            pivotTable.PivotFields!.Elements<PivotField>().First().NumberFormatId = 57;
            pivotTable.PivotFields.Elements<PivotField>().Last().NumberFormatId = 999;
            pivotTable.DataFields!.Elements<DataField>().First().NumberFormatId = 58;
        }

        using var wb = new XLWorkbook(file);
        var sheets = wb.Worksheets.Where(ws => ws.PivotTables.Any()).ToList();
        Assert.AreEqual(2, sheets.Count);
        for (var i = 0; i < 2; i++)
        {
            using var saved = PackageEditor.Save(wb);
            CollectionAssert.AreEquivalent(new[] { "57 58", string.Empty }, ReadFormatIds(saved));
        }

        // The copy has only the format of the data field.
        sheets.ForEach(ws => ws.CopyTo("Copy of " + ws.Name));
        using (var saved = PackageEditor.Save(wb))
            CollectionAssert.AreEquivalent(new[] { "57 58", string.Empty, "58", string.Empty }, ReadFormatIds(saved));

        // A format from the API replaces the id.
        foreach (var value in wb.Worksheets.SelectMany(ws => ws.PivotTables).SelectMany(pivotTable => pivotTable.Values))
            value.NumberFormat.NumberFormatId = 10;

        using (var saved = PackageEditor.Save(wb))
            CollectionAssert.AreEquivalent(new[] { "57 10", "10", "10", "10" }, ReadFormatIds(saved));

        static List<string> ReadFormatIds(MemoryStream stream)
        {
            using var document = SpreadsheetDocument.Open(stream, false);
            return document.WorkbookPart!.WorksheetParts.SelectMany(part => part.PivotTableParts).Select(part =>
            {
                var ids = part.PivotTableDefinition!.PivotFields!.Elements<PivotField>().Select(field => field.NumberFormatId?.Value)
                    .Concat(part.PivotTableDefinition.DataFields!.Elements<DataField>().Select(field => field.NumberFormatId?.Value));
                return string.Join(" ", ids.OfType<uint>());
            }).ToList();
        }
    }

    /// <summary>
    /// Read the fields of each cache as text. The attribute <c>numFmtId</c> has the format in place of the id, if the styles have
    /// the id.
    /// </summary>
    private static List<List<string>> ReadFields(MemoryStream stream)
    {
        var formats = PackageEditor.Read(stream, "xl/styles.xml").Elements(Main + "numFmts").Elements().ToDictionary(format => format.Attribute("numFmtId")!.Value, format => format.Attribute("formatCode")!.Value);
        return GetCachePaths(stream).Select(path =>
        {
            var fields = PackageEditor.Read(stream, path).Element(Main + "cacheFields")!.Elements().ToList();
            foreach (var id in fields.Select(field => field.Attribute("numFmtId")).Where(id => id is not null && formats.ContainsKey(id.Value)))
                id.Value = formats[id.Value];

            return fields.Select(field => field.ToString()).ToList();
        }).ToList();
    }

    private static List<string> GetCachePaths(MemoryStream stream)
    {
        using var document = SpreadsheetDocument.Open(stream, false);
        return document.WorkbookPart!.GetPartsOfType<PivotTableCacheDefinitionPart>().Select(part => part.Uri.OriginalString.TrimStart('/')).ToList();
    }

    /// <summary>
    /// Create a file with two pivot tables that use one cache. The styles have formats with ids that the save changes.
    /// </summary>
    private static MemoryStream CreateFile()
    {
        MemoryStream file;
        using (var wb = new XLWorkbook())
        {
            var data = wb.AddWorksheet("Data").Cell("A1").InsertData(new object[]
            {
                new object[] { "Text", "Number", "Date", "Other" },
                new object[] { "a", 1, new DateTime(2024, 1, 1), "x" },
                new object[] { "b", 2, new DateTime(2024, 2, 1), "y" },
            });
            wb.Worksheet("Data").Cell("Z2").SetValue(1).Style.NumberFormat.Format = "0.000";
            var cache = wb.PivotCaches.Add(data);
            foreach (var name in new[] { "1", "2" })
            {
                var ws = wb.AddWorksheet("P" + name);
                var pivotTable = ws.PivotTables.Add("PT" + name, ws.Cell("A1"), cache);
                pivotTable.RowLabels.Add("Text");
                pivotTable.Values.Add("Number");
            }

            file = PackageEditor.Save(wb);
        }

        PackageEditor.Edit(file, "xl/styles.xml", xml => xml
            .Replace("count=\"1\"><numFmt ", "count=\"3\"><numFmt ")
            .Replace("</numFmts>", "<numFmt numFmtId=\"170\" formatCode=\"0.0&quot;x&quot;\"/><numFmt numFmtId=\"171\" formatCode=\"yyyy/mm\"/></numFmts>"));
        using (var document = SpreadsheetDocument.Open(file, true))
        {
            var definition = document.WorkbookPart!.GetPartsOfType<PivotTableCacheDefinitionPart>().Single().PivotCacheDefinition!;
            definition.RecordCount = 2;
            definition.CacheFields!.Count = 4;
            var fields = definition.CacheFields!.Elements<CacheField>().ToList();

            // Excel has a format with the id 57 that depends on the language of the user. The styles do not have it.
            fields[0].NumberFormatId = 57;
            fields[0].Caption = "Caption";
            fields[0].PropertyName = "Property";
            fields[0].ServerField = true;
            fields[0].UniqueList = false;
            fields[0].SqlType = 4;
            fields[0].Hierarchy = 1;
            fields[0].Level = 2;
            fields[0].MappingCount = 2;
            fields[0].MemberPropertyField = true;
            fields[0].Append(
                new MemberPropertiesMap { Val = 0 },
                new MemberPropertiesMap { Val = 1 },
                new CacheFieldExtensionList(new CacheFieldExtension(new X15.CachedUniqueNames(new X15.CachedUniqueName { Index = 0, Name = "[a]" })) { Uri = "{4F2E5C28-24EA-4eb8-9CBF-B6C8F9C3D259}" }));

            // No record uses the first two items. The other items have a caption and a property of a member.
            var items = fields[0].SharedItems!;
            items.Append(
                new StringItem(new MemberPropertyIndex { Val = 1 }) { Val = "unused", Unused = true, Caption = "An item" },
                new MissingItem { Unused = true },
                new NumberItem { Val = 5, Calculated = true },
                new BooleanItem { Val = true, Unused = true },
                new ErrorItem { Val = "#N/A", Unused = true },
                new DateTimeItem { Val = new DateTime(2020, 1, 1), Unused = true });
            items.Count = 8;
            items.ContainsBlank = true;
            items.ContainsMixedTypes = true;
            items.ContainsDate = true;
            items.MinDate = new DateTime(2020, 1, 1);
            items.MaxDate = new DateTime(2020, 1, 1);
            fields[1].NumberFormatId = 170;
            fields[1].SqlType = 4;
            fields[2].NumberFormatId = 171;
            fields[3].SqlType = 12;
        }

        return file;
    }
}
