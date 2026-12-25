using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Xml.Linq;
using ClosedXML.Excel;
using ClosedXML.Tests.Utils;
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
/// The file has the items of a slicer as indexes of shared items and the cache of a slicer as an id. After a change of the pivot
/// cache, the slicer must select the same values as before. The filters of its pivot tables must agree with it.
/// </summary>
[TestFixture]
internal class PivotTableSlicerTests
{
    private const uint FirstCacheId = 73;

    [Test]
    [Issue("326")]
    public void Refresh_keeps_the_selected_values(
        [Values("row", "column", "filter", "none")] string axis,
        [Values("k", "k,j", "k,l", "k,j,l")] string selection,
        [Values] bool hasPivotFilter)
    {
        using var file = CreateFile(selection, axis: axis, hasPivotFilter: hasPivotFilter);
        using var wb = new XLWorkbook(file);
        SetValues(wb, "n", "l", "k", "l");

        GetPivotTable(wb).PivotCache.Refresh();

        // The filter does not include the new value. Without a filter, all values are selected.
        var expected = selection == "k,j,l" ? "k,l,n" : selection.Replace(",j", "");
        AssertAllSaves(wb, file => AssertSlicer(file, expected, "k,l,n"));
    }

    /// <summary>
    /// Excel writes the time 14:30 as 1899-12-30T14:30 to the shared items. Old ClosedXML versions wrote 1899-12-31T14:30. They wrote the
    /// value and not the index to the records. A cell can have the same number as a date. The records of an old version do not show that
    /// such a date is late, so this version has no source with dates.
    /// </summary>
    [Test]
    [Issue("326")]
    public void Refresh_keeps_the_selected_times(
        [Values("Excel", "Excel with dates", "old version", "new version", "new version with dates")] string source,
        [Values("row", "column", "filter", "none")] string axis,
        [Values("14:30:00", "1.14:30:00", "14:30:00,1.14:30:00")] string selection)
    {
        using var file = CreateFile(selection, ["14:30:00", "1.14:30:00", "08:00:00"], axis: axis);
        using (var document = SpreadsheetDocument.Open(file, true))
            SetSource(document, source);

        using var wb = new XLWorkbook(file);
        SetValues(wb, GetValue(2, 0), GetValue(1, 14.5), GetValue(0, 14.5), GetValue(0, 10));

        GetPivotTable(wb).PivotCache.Refresh();

        var expected = selection.Split(',').Select(value => value == "14:30:00" ? "1899-12-30T14:30:00" : "1899-12-31T14:30:00");
        AssertAllSaves(wb, saved => AssertSlicer(saved, string.Join(",", expected), "1899-12-30T10:00:00,1899-12-30T14:30:00,1899-12-31T14:30:00,1900-01-01T00:00:00"));

        XLCellValue GetValue(int days, double hours)
        {
            var time = TimeSpan.FromDays(days) + TimeSpan.FromHours(hours);
            return source.EndsWith("dates", StringComparison.Ordinal) ? new DateTime(1899, 12, 31) + time : time;
        }
    }

    /// <summary>
    /// A new pivot table must not add shared items for the same times.
    /// </summary>
    [Test]
    [Issue("326")]
    public void Records_of_an_old_version_have_a_shared_item()
    {
        using var file = CreateFile("14:30:00", ["14:30:00", "1.14:30:00", "08:00:00"]);
        using (var document = SpreadsheetDocument.Open(file, true))
            SetSource(document, "old version");

        using var wb = new XLWorkbook(file);

        Assert.IsFalse(((XLPivotCache)GetPivotTable(wb).PivotCache).GetFieldValues(0).AddSharedItemsOfRecords());
        AssertAllSaves(wb, saved => AssertSlicer(saved, "1899-12-30T14:30:00", "1899-12-30T08:00:00,1899-12-30T14:30:00,1899-12-31T14:30:00"));
    }

    /// <summary>
    /// A file can have a pivot table with fewer fields than its cache.
    /// </summary>
    [Test]
    [Issue("326")]
    public void Pivot_table_can_have_fewer_fields_than_its_cache([Values] bool isInSlicer)
    {
        using var file = CreateFile("1", ["1", "2", "3"], axis: "none", hasTwoPivotTables: isInSlicer, hasOtherCache: true);
        using (var document = SpreadsheetDocument.Open(file, true))
        {
            // The slicer uses the second field of the cache, and the pivot table has only the first field.
            var definition = GetCacheDefinition(document, "Other");
            var cacheFields = definition.CacheFields!.Elements<CacheField>().ToList();
            cacheFields[1].Remove();
            definition.CacheFields.PrependChild(cacheFields[1]);
            foreach (var record in definition.PivotTableCacheDefinitionPart!.PivotTableCacheRecordsPart!.PivotCacheRecords!.Elements<PivotCacheRecord>())
            {
                var value = record.LastChild!;
                value.Remove();
                record.PrependChild(value);
            }

            SetNumbersWithoutSharedItems(document, "Other", fieldIndex: 1, [4, 1]);
            var pivotFields = GetDefinition(document, "Other").PivotFields!;
            pivotFields.FirstChild!.Remove();
            pivotFields.Count = 1;
            GetDefinition(document, "Other").RowFields!.Elements<Field>().Single().Index = 0;
        }

        using var wb = new XLWorkbook(file);
        var cache = wb.Worksheet("Other").PivotTables.Single().PivotCache;

        foreach (var pivotTable in wb.Worksheet("P").PivotTables)
            pivotTable.PivotCache = cache;

        AssertAllSaves(wb, saved => AssertSlicer(saved, "1", "1,4", pivotTables: isInSlicer ? "PT,PT2" : "PT"));
    }

    /// <summary>
    /// A refresh updates one pivot table after the other. The first one must not use the old fields of the second one.
    /// </summary>
    [Test]
    [Issue("326")]
    public void Refresh_keeps_the_filter_if_all_pivot_tables_get_their_field_back(
        [Values("row", "filter", "none")] string axis,
        [Values] bool hasOtherFilter,
        [Values] bool isFieldFirst)
    {
        using var file = CreateFile("k", axis: axis, hasTwoPivotTables: true);
        using var wb = new XLWorkbook(file);
        var other = wb.AddWorksheet("B");
        other.Cell("A1").InsertData(new object[] { new object[] { "x", "d" }, new object[] { "m", 1 }, new object[] { "k", 2 }, new object[] { "o", 3 } });
        var cache = wb.PivotCaches.Add(other.Range("A1:B4"));
        foreach (var pivotTable in wb.Worksheet("P").PivotTables)
            pivotTable.PivotCache = cache;

        if (hasOtherFilter)
            wb.Worksheet("P").PivotTables.PivotTable("PT2").ReportFilters.Add("x").AddSelectedValue("o");

        // The field of the slicer can also get the index of a different old field.
        if (!isFieldFirst)
            other.Range("A1:B4").Value = 0;

        other.Cell(1, isFieldFirst ? 1 : 2).InsertData(new[] { "a", "m", "k", "o" });
        if (!isFieldFirst)
            other.Cell("A1").Value = "x";

        cache.Refresh();

        AssertAllSaves(wb, saved => AssertSlicer(saved, "k", "k,m,o", pivotTables: "PT,PT2"));
    }

    /// <summary>
    /// The slicer takes the selected values and the rule for new values from the same pivot table.
    /// </summary>
    [Test]
    [Issue("326")]
    public void New_value_follows_the_pivot_table_with_the_new_filter(
        [Values("PT", "PT2")] string changedTable,
        [Values] bool includesNewItems,
        [Values] bool hasNewSelection,
        [Values] bool isSavedBetween,
        [Values] bool hasNewCache)
    {
        using var file = CreateFile("k", axis: "filter", hasTwoPivotTables: true);
        using (var document = SpreadsheetDocument.Open(file, true))
        {
            foreach (var name in new[] { "PT", "PT2" })
                GetDefinition(document, name).PivotFields!.Elements<PivotField>().First().IncludeNewItemsInFilter = !includesNewItems;
        }

        using var wb = new XLWorkbook(file);
        var filter = wb.Worksheet("P").PivotTables.PivotTable(changedTable).ReportFilters.Single();
        filter.IncludeNewItemsInFilter = includesNewItems;
        if (hasNewSelection)
            filter.AddSelectedValue("l");

        if (isSavedBetween)
            wb.Save(validate: false);

        SetValues(wb, "k", "j", "l", "n");
        if (hasNewCache)
        {
            // The pivot table with the old filter gets the new cache first.
            var cache = wb.PivotCaches.Add(wb.Worksheet("Data").Range("A1:C5"));
            foreach (var pivotTable in wb.Worksheet("P").PivotTables.OrderBy(pivotTable => pivotTable.Name == changedTable))
                pivotTable.PivotCache = cache;
        }
        else
        {
            GetPivotTable(wb).PivotCache.Refresh();
        }

        var expected = "k" + (hasNewSelection ? ",l" : "") + (includesNewItems ? ",n" : "");
        AssertAllSaves(wb, saved => AssertSlicer(saved, expected, "j,k,l,n", pivotTables: "PT,PT2"));
    }

    [Test]
    [Issue("326")]
    public void Refresh_without_a_selected_value_removes_the_filter([Values("row", "filter", "none")] string axis)
    {
        using var file = CreateFile("k", axis: axis);
        using var wb = new XLWorkbook(file);
        SetValues(wb, "n", "l", "l");

        GetPivotTable(wb).PivotCache.Refresh();

        AssertAllSaves(wb, file => AssertSlicer(file, "l,n", "l,n"));
    }

    [Test]
    [Issue("326")]
    public void New_value_is_selected_if_the_filter_includes_new_items([Values("row", "filter", "none")] string axis)
    {
        using var file = CreateFile("k", axis: axis);
        using (var document = SpreadsheetDocument.Open(file, true))
            GetDefinition(document, "PT").PivotFields!.Elements<PivotField>().First().IncludeNewItemsInFilter = true;

        using var wb = new XLWorkbook(file);
        SetValues(wb, "n", "l", "k");
        GetPivotTable(wb).PivotCache.Refresh();
        AssertAllSaves(wb, file => AssertSlicer(file, "k,n", "k,l,n"));

        // The new field has the same property.
        SetValues(wb, "k", "l", "m");
        GetPivotTable(wb).PivotCache.Refresh();
        AssertAllSaves(wb, file => AssertSlicer(file, "k,m", "k,l,m"));
    }

    [Test]
    [Issue("326")]
    public void Selection_stays_after_several_refreshes([Values] bool isSavedBetween)
    {
        using var file = CreateFile("k,l");
        using var wb = new XLWorkbook(file);
        foreach (var (values, selection, items) in new[] { ("n,l,k", "k,l", "k,l,n"), ("l,n,m", "l", "l,m,n"), ("k,n,l", "l", "k,l,n") })
        {
            SetValues(wb, values.Split(',').Select(value => (XLCellValue)value).ToArray());
            GetPivotTable(wb).PivotCache.Refresh();
            if (isSavedBetween)
            {
                var saved = Save(wb);
                AssertSlicer(saved, selection, items);
            }
        }

        AssertAllSaves(wb, file => AssertSlicer(file, "l", "k,l,n"));
    }

    [Test]
    [Issue("326")]
    public void Items_have_the_order_of_the_slicer_cache([Values] bool isDescending)
    {
        using var file = CreateFile("k");
        using (var document = SpreadsheetDocument.Open(file, true))
            GetSlicerCache(document).Descendants<X14.TabularSlicerCache>().Single().SortOrder = isDescending ? X14.TabularSlicerCacheSortOrderValues.Descending : X14.TabularSlicerCacheSortOrderValues.Ascending;

        using var wb = new XLWorkbook(file);
        SetValues(wb, "n", 10, "k", 9, Blank.Value, "a", true);
        GetPivotTable(wb).PivotCache.Refresh();

        var saved = Save(wb);
        CollectionAssert.AreEqual(isDescending ? new[] { 6, 0, 2, 5, 1, 3, 4 } : new[] { 3, 1, 5, 2, 0, 6, 4 }, ReadItems(saved).Select(item => item.Index));
        AssertSlicer(saved, "k", ",10,9,a,k,n,TRUE");
    }

    /// <summary>
    /// The pivot table of the file has a second cache with the same field.
    /// </summary>
    /// <param name="cacheName">The new cache of the pivot table: a cache of a new range or the second cache.</param>
    /// <param name="otherCacheId">The id in the extension list of the second cache. Null for a cache without an extension list.</param>
    [Test]
    [Issue("326")]
    public void Slicer_uses_the_new_cache_of_its_pivot_table([Values("new", "other")] string cacheName, [Values(null, 0u, 1u, 74u)] uint? otherCacheId)
    {
        using var file = CreateFile("k,j", hasOtherCache: true, otherCacheId: otherCacheId);
        using var wb = new XLWorkbook(file);
        var otherTable = wb.Worksheet("Other").PivotTables.Single();
        if (cacheName == "new")
        {
            var range = wb.AddWorksheet("NewData").Cell("A1").InsertData(new object[] { new object[] { "x", "A" }, new object[] { 1, "m" }, new object[] { 2, "k" } });
            GetPivotTable(wb).PivotCache = wb.PivotCaches.Add(range);
        }
        else
        {
            GetPivotTable(wb).PivotCache = otherTable.PivotCache;
        }

        AssertAllSaves(wb, saved =>
        {
            AssertSlicer(saved, "k", cacheName == "new" ? "k,m" : "k,z", expectedCacheId: cacheName == "other" && otherCacheId > 0 ? otherCacheId : null);
            using var document = SpreadsheetDocument.Open(saved, false);
            Assert.AreEqual(cacheName == "new" ? "A" : "a", GetSlicerCache(document).SourceName!.Value);

            // The file does not have the old cache, because no object uses it.
            Assert.AreEqual(cacheName == "new" ? 2 : 1, document.WorkbookPart!.PivotTableCacheDefinitionParts.Count());
        });
    }

    [Test]
    [Issue("326")]
    public void Cache_from_a_different_workbook_becomes_the_cache_of_the_slicer()
    {
        using var file = CreateFile("k,j");
        using var wb = new XLWorkbook(file);
        using var other = new XLWorkbook();
        var range = other.AddWorksheet().Cell("A1").InsertData(new object[] { new object[] { "x", "a" }, new object[] { 1, "m" }, new object[] { 2, "k" } });

        GetPivotTable(wb).PivotCache = other.PivotCaches.Add(range);

        AssertAllSaves(wb, saved => AssertSlicer(saved, "k", "k,m"));
    }

    /// <summary>
    /// A loaded field with only numbers has no shared items, if no pivot table has it on an axis.
    /// </summary>
    [Test]
    [Issue("326")]
    public void Items_have_the_values_of_the_records_if_the_new_field_has_no_shared_items([Values("row", "filter", "none")] string axis)
    {
        using var file = CreateFile("1", ["1", "2", "3"], axis: axis, hasOtherCache: true);
        using (var document = SpreadsheetDocument.Open(file, true))
            SetNumbersWithoutSharedItems(document, "Other", 4, 1);

        using var wb = new XLWorkbook(file);
        GetPivotTable(wb).PivotCache = wb.Worksheet("Other").PivotTables.Single().PivotCache;

        AssertAllSaves(wb, saved => AssertSlicer(saved, "1", "1,4"));
    }

    [Test]
    [Issue("326")]
    public void Slicer_with_two_pivot_tables_keeps_the_cache_that_one_of_them_uses([Values("PT", "PT2")] string changedTable, [Values] bool isSavedBetween)
    {
        using var file = CreateFile("k,j", hasTwoPivotTables: true);
        using var wb = new XLWorkbook(file);
        var tables = wb.Worksheet("P").PivotTables;
        var otherTable = changedTable == "PT" ? "PT2" : "PT";
        var cache = wb.PivotCaches.Add(wb.AddWorksheet("NewData").Cell("A1").InsertData(new object[] { new object[] { "a", "d" }, new object[] { "m", 1 }, new object[] { "k", 2 } }));
        tables.PivotTable(changedTable).PivotCache = cache;
        if (isSavedBetween)
        {
            AssertAllSaves(wb, saved =>
            {
                AssertSlicer(saved, "j,k", "j,k,l", FirstCacheId, otherTable);
                AssertTimeline(saved, isFiltered: true, FirstCacheId, otherTable);
            });
        }

        // The other pivot table keeps the slicer and its filter after a refresh.
        SetValues(wb, "j", "n");
        tables.PivotTable(otherTable).PivotCache.Refresh();
        if (isSavedBetween)
            AssertAllSaves(wb, saved => AssertSlicer(saved, "j", "j,n", FirstCacheId, otherTable));

        // A save deletes the reference to the pivot table with the different cache.
        tables.PivotTable(otherTable).PivotCache = cache;
        var names = isSavedBetween ? otherTable : "PT,PT2";
        AssertAllSaves(wb, saved =>
        {
            AssertSlicer(saved, isSavedBetween ? "k,m" : "k", "k,m", null, names);
            AssertTimeline(saved, isFiltered: true, null, names);
        });
    }

    [Test]
    [Issue("326")]
    public void Selection_of_the_slicer_follows_a_new_filter([Values] bool isRefreshed, [Values] bool isSavedBetween)
    {
        using var file = CreateFile("k", axis: "filter");
        using var wb = new XLWorkbook(file);
        if (isRefreshed)
        {
            SetValues(wb, "n", "l", "k", "j");
            GetPivotTable(wb).PivotCache.Refresh();
        }

        if (isSavedBetween)
            Save(wb);

        GetPivotTable(wb).ReportFilters.Single().AddSelectedValue("j");
        AssertAllSaves(wb, saved => AssertSlicer(saved, "j,k", isRefreshed ? "j,k,l,n" : "j,k,l"));

        // The field without an axis has no filter.
        GetPivotTable(wb).ReportFilters.Clear();
        AssertAllSaves(wb, saved => AssertSlicer(saved, isRefreshed ? "j,k,l,n" : "j,k,l", isRefreshed ? "j,k,l,n" : "j,k,l"));
    }

    [Test]
    [Issue("326")]
    public void Refresh_uses_the_new_filter_of_one_pivot_table_for_all_pivot_tables_of_the_slicer([Values("PT", "PT2")] string changedTable)
    {
        using var file = CreateFile("k", axis: "filter", hasTwoPivotTables: true);
        using var wb = new XLWorkbook(file);
        wb.Worksheet("P").PivotTables.PivotTable(changedTable).ReportFilters.Single().AddSelectedValue("l");
        SetValues(wb, "n", "l", "k", "j");

        GetPivotTable(wb).PivotCache.Refresh();

        AssertAllSaves(wb, saved => AssertSlicer(saved, "k,l", "j,k,l,n", FirstCacheId, "PT,PT2"));
    }

    /// <summary>
    /// A pivot table gets new fields each time it gets a cache, also if the cache is the same one.
    /// </summary>
    [Test]
    [Issue("326")]
    public void New_filter_stays_if_the_pivot_table_gets_its_cache_again()
    {
        using var file = CreateFile("k", axis: "filter", hasTwoPivotTables: true);
        using var wb = new XLWorkbook(file);
        var pivotTable = GetPivotTable(wb);
        pivotTable.ReportFilters.Single().AddSelectedValue("l");

        pivotTable.PivotCache = pivotTable.PivotCache;

        CollectionAssert.AreEquivalent(new[] { "k", "l" }, pivotTable.ReportFilters.Single().SelectedValues.Select(value => value.ToString()));
    }

    [Test]
    [Issue("326")]
    public void Slicer_goes_if_the_cache_no_longer_has_its_field([Values] bool isSavedBetween, [Values] bool isFieldRestored)
    {
        using var file = CreateFile("k,j");
        using var wb = new XLWorkbook(file);
        wb.Worksheet("Data").Cell("A1").Value = "x";
        GetPivotTable(wb).PivotCache.Refresh();
        if (isSavedBetween)
        {
            var saved = Save(wb);
            AssertCacheCount(saved, 0, 1);
        }

        if (!isFieldRestored)
        {
            AssertAllSaves(wb, saved => AssertCacheCount(saved, 0, 1));
            return;
        }

        wb.Worksheet("Data").Cell("A1").Value = "a";
        SetValues(wb, "l", "k");
        GetPivotTable(wb).PivotCache.Refresh();
        if (isSavedBetween)
            AssertAllSaves(wb, saved => AssertCacheCount(saved, 0, 1));
        else
            AssertAllSaves(wb, saved => AssertSlicer(saved, "k", "k,l"));
    }

    [Test]
    [Issue("326")]
    public void Slicer_has_no_items_if_the_source_has_no_records()
    {
        using var file = CreateFile("k,j");
        using var wb = new XLWorkbook(file);
        var cache = GetPivotTable(wb).PivotCache;
        wb.Worksheet("Data").Range("A1:C1").CopyTo(wb.AddWorksheet("Empty").Cell("A1"));
        GetPivotTable(wb).PivotCache = wb.PivotCaches.Add(wb.Worksheet("Empty").Range("A1:C1"));
        var savedWithoutItems = Save(wb);
        using (var document = SpreadsheetDocument.Open(savedWithoutItems, false))
            Assert.IsNull(GetSlicerCache(document).Descendants<X14.TabularSlicerCache>().Single().TabularSlicerCacheItems);

        GetPivotTable(wb).PivotCache = cache;
        var savedAgain = Save(wb);
        AssertSlicer(savedAgain, "j,k,l", "j,k,l");
    }

    /// <summary>
    /// The items of a slicer of a field with groups are indexes of the groups. A refresh removes the groups.
    /// </summary>
    [Test]
    [Issue("326")]
    public void Refresh_of_a_field_with_groups_selects_all_values([Values] bool isRefreshed)
    {
        using var file = CreateFile("k", hasPivotFilter: false, axis: "none");
        using (var document = SpreadsheetDocument.Open(file, true))
        {
            var field = GetCacheDefinition(document, "PT").CacheFields!.Elements<CacheField>().First();
            field.FieldGroup = new FieldGroup(
                new DiscreteProperties(new FieldItem { Val = 0 }, new FieldItem { Val = 0 }, new FieldItem { Val = 1 }) { Count = 3 },
                new GroupItems(new StringItem { Val = "g1" }, new StringItem { Val = "g2" }) { Count = 2 }) { Base = 0 };
        }

        var parts = ReadSlicerParts(file);
        using var wb = new XLWorkbook(file);
        if (!isRefreshed)
        {
            AssertAllSaves(wb, saved => CollectionAssert.AreEqual(parts, ReadSlicerParts(saved)));
            return;
        }

        GetPivotTable(wb).PivotCache.Refresh();
        AssertAllSaves(wb, saved => AssertSlicer(saved, "j,k,l", "j,k,l"));
    }

    [Test]
    [Issue("326")]
    public void Slicer_loses_a_pivot_table_if_its_new_field_has_groups()
    {
        using var file = CreateFile("k", axis: "none", hasOtherCache: true);
        using (var document = SpreadsheetDocument.Open(file, true))
        {
            GetCacheDefinition(document, "Other").CacheFields!.Elements<CacheField>().First().FieldGroup = new FieldGroup(
                new DiscreteProperties(new FieldItem { Val = 0 }, new FieldItem { Val = 0 }) { Count = 2 },
                new GroupItems(new StringItem { Val = "g1" }) { Count = 1 }) { Base = 0 };
        }

        using var wb = new XLWorkbook(file);
        GetPivotTable(wb).PivotCache = wb.Worksheet("Other").PivotTables.Single().PivotCache;

        // The timeline stays, because the other cache has its field.
        AssertAllSaves(wb, saved => AssertCacheCount(saved, 0, 1));
    }

    /// <summary>
    /// The attribute 'nd' of an item is for a value without data. In the pivot cache, a shared item without a record has the
    /// attribute 'u'.
    /// </summary>
    [Test]
    [Issue("326")]
    public void Item_without_a_record_has_no_data([Values("showItemsWithDataAtTop", "showItemsWithNoData", "none")] string crossFilter)
    {
        using var file = CreateFile("k,l", axis: "none", hasOtherCache: true);
        using (var document = SpreadsheetDocument.Open(file, true))
        {
            GetSlicerCache(document).Descendants<X14.TabularSlicerCache>().Single().CrossFilter = new X14.SlicerCacheCrossFilterValues(crossFilter);
            var sharedItems = GetCacheDefinition(document, "Other").CacheFields!.Elements<CacheField>().First().SharedItems!;
            sharedItems.AppendChild(new StringItem { Val = "l", Unused = true });
            sharedItems.AppendChild(new StringItem { Val = "b", Unused = true });
            sharedItems.Count = 4;
        }

        using var wb = new XLWorkbook(file);
        GetPivotTable(wb).PivotCache = wb.Worksheet("Other").PivotTables.Single().PivotCache;

        AssertAllSaves(wb, saved =>
        {
            AssertSlicer(saved, "k,l", "b,k,l,z");
            var expected = crossFilter switch
            {
                "none" => new (int, bool?)[] { (3, null), (0, null), (2, null), (1, null) },
                "showItemsWithNoData" => [(3, true), (0, null), (2, true), (1, null)],
                _ => [(0, null), (1, null), (3, true), (2, true)]
            };
            CollectionAssert.AreEqual(expected, ReadItems(saved).Select(item => (item.Index, item.NoData)));
        });
    }

    /// <summary>
    /// A file can have two shared items with one value.
    /// </summary>
    [Test]
    [Issue("326")]
    public void Value_with_two_items_is_selected_if_one_of_them_is_selected([Values("k", "j", "l")] string selection)
    {
        using var file = CreateFile(selection, axis: "none");
        using (var document = SpreadsheetDocument.Open(file, true))
            GetCacheDefinition(document, "PT").CacheFields!.Elements<CacheField>().First().SharedItems!.Elements<StringItem>().ElementAt(1).Val = "K";

        using var wb = new XLWorkbook(file);
        SetValues(wb, "l", "k");
        GetPivotTable(wb).PivotCache.Refresh();

        AssertAllSaves(wb, saved => AssertSlicer(saved, selection == "j" ? "k" : selection, "k,l"));
    }

    [Test]
    [Issue("326")]
    public void Timeline_uses_the_cache_of_its_pivot_table([Values] bool isNewCache, [Values] bool isFieldRemoved, [Values] bool isFieldMoved)
    {
        using var file = CreateFile("k");
        using var wb = new XLWorkbook(file);
        var data = wb.Worksheet("Data");
        if (isFieldRemoved)
            data.Cell("C1").Value = "x";
        else
            data.Cell("C1").Value = "D";

        if (isFieldMoved)
            data.Column(3).InsertColumnsBefore(1);

        if (isNewCache)
            GetPivotTable(wb).PivotCache = wb.PivotCaches.Add(data.RangeUsed());
        else
            GetPivotTable(wb).PivotCache.Refresh();

        AssertAllSaves(wb, saved =>
        {
            AssertSlicer(saved, "k", "j,k,l");
            if (isFieldRemoved)
            {
                AssertCacheCount(saved, 1, 0);
                return;
            }

            AssertTimeline(saved, isFiltered: true);
            using var document = SpreadsheetDocument.Open(saved, false);
            Assert.AreEqual("D", GetTimelineCache(document).SourceName!.Value);
        });
    }

    [Test]
    [Issue("326")]
    public void Refresh_does_not_add_a_filter_for_a_timeline_without_a_filter()
    {
        using var file = CreateFile("k", hasTimelineFilter: false);
        using var wb = new XLWorkbook(file);

        GetPivotTable(wb).PivotCache.Refresh();

        AssertAllSaves(wb, saved => AssertTimeline(saved, isFiltered: false));
    }

    /// <summary>
    /// The timeline of a data model has its own pivot cache. This cache and the caches of the pivot tables must have the same source.
    /// </summary>
    [Test]
    [Issue("326")]
    public void Timeline_with_its_own_cache_keeps_only_pivot_tables_with_the_same_source([Values] bool hasSameSource)
    {
        using var file = CreateFile("k", hasOtherCache: true, otherCacheId: 74);
        using (var document = SpreadsheetDocument.Open(file, true))
            GetTimelineCache(document).TimelineState!.PivotCacheId = 74;

        using var wb = new XLWorkbook(file);
        GetPivotTable(wb).PivotCache.Refresh();
        AssertAllSaves(wb, saved => Assert.AreEqual(74, ReadTimelinePivotCacheId(saved)));

        var range = hasSameSource ? wb.Worksheet("Data").Range("A1:C4") : wb.Worksheet("Data").Range("A1:C3");
        GetPivotTable(wb).PivotCache = wb.PivotCaches.Add(range);

        AssertAllSaves(wb, saved =>
        {
            AssertCacheCount(saved, 1, hasSameSource ? 1 : 0);
            if (hasSameSource)
                Assert.AreEqual(74, ReadTimelinePivotCacheId(saved));
        });
    }

    [Test]
    [Issue("326")]
    public void Save_without_a_change_keeps_the_slicer_parts(
        [Values("k", "k,j,l", "")] string selection,
        [Values("row", "filter", "none")] string axis,
        [Values] bool hasPivotFilter,
        [Values] bool hasInvalidFile)
    {
        using var file = CreateFile(selection, axis: axis, hasPivotFilter: hasPivotFilter && selection.Length > 0, hasTwoPivotTables: true, hasOtherCache: true);
        if (hasInvalidFile)
        {
            // The slicer has a pivot table with a different cache, an item without a shared item and invalid numbers.
            using var document = SpreadsheetDocument.Open(file, true);
            GetSlicerCache(document).Descendants<X14.SlicerCachePivotTable>().Last().TabId = document.WorkbookPart!.Workbook!.Sheets!.Elements<Sheet>().Single(sheet => sheet.Name == "Other").SheetId!.Value;
            GetSlicerCache(document).Descendants<X14.SlicerCachePivotTable>().Last().Name = "Other";
            GetSlicerCache(document).Descendants<X14.TabularSlicerCacheItem>().Last().Atom = 50;
        }

        var parts = ReadSlicerParts(file);
        using var wb = new XLWorkbook(file);

        AssertAllSaves(wb, saved => CollectionAssert.AreEqual(parts, ReadSlicerParts(saved)));
    }

    [Test]
    [Issue("326")]
    public void Refresh_ignores_invalid_items_of_a_file()
    {
        using var file = CreateFile("k");
        using (var document = SpreadsheetDocument.Open(file, true))
        {
            var items = GetSlicerCache(document).Descendants<X14.TabularSlicerCacheItem>().ToList();
            items[2].Atom = new UInt32Value { InnerText = "x" };
            items[1].IsSelected = new BooleanValue { InnerText = "x" };
        }

        using var wb = new XLWorkbook(file);
        GetPivotTable(wb).PivotCache.Refresh();

        // The slicer has no valid item for the value 'l', thus the value is not unselected.
        AssertAllSaves(wb, saved => AssertSlicer(saved, "k,l", "j,k,l"));
    }

    [Test]
    [Issue("326")]
    public void Change_of_a_deleted_pivot_table_does_not_change_the_slicer()
    {
        using var file = CreateFile("k", hasTwoPivotTables: true);
        using var wb = new XLWorkbook(file);
        wb.Worksheet("P").PivotTables.Delete("PT");
        var pivotTable = wb.Worksheet("P").PivotTables.Single();
        SetValues(wb, "n", "l", "k", "j");

        pivotTable.PivotCache.Refresh();

        AssertAllSaves(wb, saved => AssertSlicer(saved, "k", "j,k,l,n", FirstCacheId, "PT2"));
    }

    /// <summary>
    /// The workbook part can have two relationships to one part, and the sheet too.
    /// </summary>
    [Test]
    [Issue("326")]
    public void File_can_have_two_relationships_to_one_cache_part([Values("load", "refresh", "removal")] string change)
    {
        using var file = CreateFile("k");
        string sheetPath;
        using (var document = SpreadsheetDocument.Open(file, true))
        {
            var sheetPart = document.WorkbookPart!.WorksheetParts.Single(part => part.SlicersParts.Any());
            sheetPath = sheetPart.Uri.OriginalString.Replace("/xl/worksheets/", "xl/worksheets/_rels/");
            document.WorkbookPart.Workbook!.Descendants<X14.SlicerCaches>().Single().AppendChild(new X14.SlicerCache { Id = "Second" + document.WorkbookPart.GetIdOfPart(document.WorkbookPart.GetPartsOfType<SlicerCachePart>().Single()) });
            sheetPart.Worksheet!.Descendants<X14.SlicerList>().Single().AppendChild(new X14.SlicerRef { Id = "Second" + sheetPart.GetIdOfPart(sheetPart.SlicersParts.Single()) });
        }

        foreach (var path in new[] { "xl/_rels/workbook.xml.rels", sheetPath + ".rels" })
        {
            PackageEditor.Edit(file, path, text =>
            {
                var relationships = XElement.Parse(text);
                foreach (var relationship in relationships.Elements().Where(element => element.Attribute("Target")!.Value.Contains("slicer", StringComparison.OrdinalIgnoreCase) || element.Attribute("Target")!.Value.Contains("timeline", StringComparison.OrdinalIgnoreCase)).ToList())
                {
                    var second = new XElement(relationship);
                    second.SetAttributeValue("Id", "Second" + relationship.Attribute("Id")!.Value);
                    relationships.Add(second);
                }

                return relationships.ToString();
            });
        }

        using var wb = new XLWorkbook(file);
        SetValues(wb, "n", "k");
        if (change == "removal")
        {
            wb.Worksheet("Data").Cell("A1").Value = "x";
            wb.Worksheet("Data").Cell("C1").Value = "y";
        }

        if (change != "load")
            GetPivotTable(wb).PivotCache.Refresh();

        AssertAllSaves(wb, saved =>
        {
            using var document = SpreadsheetDocument.Open(saved, false);
            var workbookPart = document.WorkbookPart!;
            if (change == "removal")
            {
                Assert.IsFalse(workbookPart.Parts.Any(part => part.OpenXmlPart is SlicerCachePart or TimeLineCachePart));
                Assert.IsFalse(workbookPart.Workbook!.Descendants<X14.SlicerCache>().Any());
                Assert.IsFalse(workbookPart.WorksheetParts.SelectMany(part => part.Parts).Any(part => part.OpenXmlPart is SlicersPart or TimeLinePart));
                Assert.IsFalse(workbookPart.WorksheetParts.SelectMany(part => part.Worksheet!.Descendants<X14.SlicerRef>()).Any());
                AssertValid(document);
                return;
            }

            var tabular = workbookPart.GetPartsOfType<SlicerCachePart>().Distinct().Single().SlicerCacheDefinition!.Descendants<X14.TabularSlicerCache>().Single();
            Assert.AreEqual(change == "load" ? 3 : 2, tabular.TabularSlicerCacheItems!.ChildElements.Count);
            Assert.AreEqual(2, workbookPart.GetPartsOfType<TimeLineCachePart>().Count());
        });
    }

    [Test]
    [Issue("326")]
    public void Timeline_keeps_its_filter_if_the_field_comes_back([Values] bool hasOwnCache, [Values] bool isNewCache, [Values] bool hasTwoTimelines)
    {
        using var file = CreateFile("k", hasOtherCache: true, otherCacheId: 74);
        using (var document = SpreadsheetDocument.Open(file, true))
        {
            if (hasOwnCache)
                GetTimelineCache(document).TimelineState!.PivotCacheId = 74;

            if (hasTwoTimelines)
            {
                var definition = (X15.TimelineCacheDefinition)GetTimelineCache(document).CloneNode(true);
                document.WorkbookPart!.AddNewPart<TimeLineCachePart>().TimelineCacheDefinition = definition;
            }
        }

        using var wb = new XLWorkbook(file);
        var pivotTable = GetPivotTable(wb);
        var cache = pivotTable.PivotCache;
        if (isNewCache)
        {
            pivotTable.PivotCache = wb.PivotCaches.Add(wb.AddWorksheet("NewData").Cell("A1").InsertData(new object[] { new object[] { "a", "v" }, new object[] { "k", 1 } }));
            pivotTable.PivotCache = cache;
        }
        else
        {
            wb.Worksheet("Data").Cell("C1").Value = "x";
            cache.Refresh();
            cache.Refresh();
            wb.Worksheet("Data").Cell("C1").Value = "d";
            cache.Refresh();
        }

        AssertAllSaves(wb, saved =>
        {
            using var document = SpreadsheetDocument.Open(saved, false);
            var filter = GetDefinition(document, "PT").Descendants<PivotFilter>().Single();
            Assert.AreEqual(2, filter.Field!.Value);
            Assert.AreEqual(hasOwnCache ? 74 : FirstCacheId, document.WorkbookPart!.GetPartsOfType<TimeLineCachePart>().First().TimelineCacheDefinition!.TimelineState!.PivotCacheId!.Value);
            AssertValid(document);
        });
    }

    /// <summary>
    /// The slicer keeps the cache of the pivot table <c>PT2</c>, so <c>PT</c> has its own filter.
    /// </summary>
    [Test]
    [Issue("326")]
    public void Pivot_table_with_a_different_cache_keeps_its_own_filter([Values("refresh", "same", "third", "goneField")] string change)
    {
        using var file = CreateFile("k", axis: "filter", hasTwoPivotTables: true);
        using var wb = new XLWorkbook(file);
        var pivotTable = GetPivotTable(wb);
        var newData = wb.AddWorksheet("NewData");
        var range = newData.Cell("A1").InsertData(new object[] { new object[] { "a", "d" }, new object[] { "m", 1 }, new object[] { "k", 2 }, new object[] { "o", 3 } });
        pivotTable.PivotCache = wb.PivotCaches.Add(range);
        pivotTable.ReportFilters.Single().AddSelectedValue("m");

        switch (change)
        {
            case "refresh":
                pivotTable.PivotCache.Refresh();
                break;
            case "same":
                pivotTable.PivotCache = pivotTable.PivotCache;
                break;
            case "third":
                pivotTable.PivotCache = wb.PivotCaches.Add(wb.AddWorksheet("Third").Cell("A1").InsertData(new object[] { new object[] { "a", "d" }, new object[] { "o", 1 }, new object[] { "k", 2 }, new object[] { "m", 3 } }));
                break;
            default:
                newData.Cell("A1").Value = "x";
                pivotTable.PivotCache.Refresh();
                newData.Cell("A1").Value = "a";
                pivotTable.PivotCache.Refresh();
                pivotTable.ReportFilters.Add("a");
                pivotTable.PivotCache.Refresh();
                break;
        }

        if (change != "goneField")
            CollectionAssert.AreEquivalent(new[] { "k", "m" }, pivotTable.ReportFilters.Single().SelectedValues.Select(value => value.ToString()));

        AssertAllSaves(wb, saved => AssertSlicer(saved, "k", "j,k,l", FirstCacheId, "PT2"));

        // The cache of the slicer gives its selection to the pivot table.
        pivotTable.PivotCache = wb.Worksheet("P").PivotTables.PivotTable("PT2").PivotCache;
        AssertAllSaves(wb, saved => AssertSlicer(saved, "k", "j,k,l", FirstCacheId, "PT2"));
    }

    [Test]
    [Issue("326")]
    public void Pivot_table_without_its_field_gets_its_own_filter_back()
    {
        using var file = CreateFile("k", axis: "none", hasTwoPivotTables: true);
        using var wb = new XLWorkbook(file);
        var newData = wb.AddWorksheet("NewData");
        var range = newData.Cell("A1").InsertData(new object[] { new object[] { "a", "d" }, new object[] { "m", 1 }, new object[] { "k", 2 }, new object[] { "o", 3 } });
        var pivotTable = GetPivotTable(wb);
        pivotTable.PivotCache = wb.PivotCaches.Add(range);
        newData.Cell("A1").Value = "x";
        pivotTable.PivotCache.Refresh();

        // The slicer gets a different selection in the meantime.
        var otherTable = wb.Worksheet("P").PivotTables.PivotTable("PT2");
        otherTable.ReportFilters.Add("a").AddSelectedValue("l");
        otherTable.PivotCache.Refresh();
        newData.Cell("A1").Value = "a";
        pivotTable.PivotCache.Refresh();
        wb.Worksheet("P").PivotTables.Delete("PT2");

        AssertAllSaves(wb, saved => AssertSlicer(saved, "k", "k,m,o"));
    }

    /// <summary>
    /// A field of a file can have shared items for only some of the values of its records.
    /// </summary>
    [Test]
    [Issue("326")]
    public void Items_have_all_values_of_the_records(
        [Values("row", "filter", "none")] string axis,
        [Values("1", "1,2,3")] string selection,
        [Values("none", "one", "two")] string otherSelection)
    {
        using var file = CreateFile(selection, ["1", "2", "3"], axis: axis, hasOtherCache: true);
        using (var document = SpreadsheetDocument.Open(file, true))
            SetNumbersWithoutSharedItems(document, "Other", 4, 1);

        using var wb = new XLWorkbook(file);
        var otherTable = wb.Worksheet("Other").PivotTables.Single();
        if (otherSelection != "none")
            otherTable.ReportFilters.Add("a").AddSelectedValue(4);

        if (otherSelection == "two")
            otherTable.ReportFilters.Single().AddSelectedValue(1);

        GetPivotTable(wb).PivotCache = otherTable.PivotCache;

        // The other pivot table keeps its filter.
        if (otherSelection != "none")
            CollectionAssert.AreEquivalent(otherSelection == "one" ? new[] { 4 } : [4, 1], otherTable.ReportFilters.Single().SelectedValues.Select(value => (int)value.GetNumber()));

        AssertAllSaves(wb, saved =>
        {
            AssertSlicer(saved, selection == "1" ? "1" : "1,4", "1,4");
            if (otherSelection == "none")
                return;

            using var document = SpreadsheetDocument.Open(saved, false);
            var items = GetDefinition(document, "Other").PivotFields!.Elements<PivotField>().First().Items!.Elements<Item>().Where(item => item.Index is not null);
            CollectionAssert.AreEquivalent(new[] { 0, 1 }, items.Select(item => (int)item.Index!.Value));
        });
    }

    /// <summary>
    /// The filter of the other pivot table does not have the new values.
    /// </summary>
    [Test]
    [Issue("326")]
    public void New_shared_items_do_not_change_the_filter_of_a_different_pivot_table([Values] bool includesNewItems)
    {
        using var file = CreateFile("1", ["1", "2", "3"], axis: "none", hasOtherCache: true);
        using (var document = SpreadsheetDocument.Open(file, true))
            SetNumbersWithoutSharedItems(document, "Other", 4, 1, 7);

        using var wb = new XLWorkbook(file);
        var otherTable = wb.Worksheet("Other").PivotTables.Single();
        var filter = otherTable.ReportFilters.Add("a").AddSelectedValue(4).AddSelectedValue(1);
        filter.IncludeNewItemsInFilter = includesNewItems;

        GetPivotTable(wb).PivotCache = otherTable.PivotCache;

        CollectionAssert.AreEquivalent(includesNewItems ? new[] { 4, 1, 7 } : [4, 1], otherTable.ReportFilters.Single().SelectedValues.Select(value => (int)value.GetNumber()));
        AssertAllSaves(wb, saved => AssertSlicer(saved, "1", "1,4,7"));
    }

    /// <summary>
    /// A pivot table without the slicer uses the same cache and adds a shared item to the field.
    /// </summary>
    [Test]
    [Issue("326")]
    public void New_shared_item_of_a_different_pivot_table_gets_an_item([Values("1", "1,2,3")] string selection)
    {
        using var file = CreateFile(selection, ["1", "2", "3"], axis: "none");
        RemoveLastSharedItem(file, "PT");

        using var wb = new XLWorkbook(file);
        var newTable = wb.AddWorksheet("New").PivotTables.Add("New", wb.Worksheet("New").Cell("A5"), GetPivotTable(wb).PivotCache);
        newTable.ReportFilters.Add("a").AddSelectedValue(3);

        for (var i = 0; i < 2; i++)
        {
            CollectionAssert.AreEqual(new[] { 0, 1, 2 }, ReadItems(Save(wb)).Select(item => item.Index));
            using var document = SpreadsheetDocument.Open(Save(wb), false);
            var selected = GetSlicerCache(document).Descendants<X14.TabularSlicerCacheItem>().Where(item => item.IsSelected?.Value == true).Select(item => (int)item.Atom!.Value);
            CollectionAssert.AreEqual(selection == "1" ? new[] { 0 } : [0, 1, 2], selected);
        }
    }

    /// <summary>
    /// The user selects a value that has no shared item yet. The slicer has one selection, so it takes the new filter. The order of the
    /// pivot tables has no effect.
    /// </summary>
    [Test]
    [Issue("326")]
    public void Selected_value_without_a_shared_item_changes_the_slicer([Values("PT", "PT2")] string changedTable, [Values("1", "1,2")] string selection, [Values] bool includesNewItems)
    {
        using var file = CreateFile(selection, ["1", "2", "4", "3"], axis: "filter", hasTwoPivotTables: true);
        RemoveLastSharedItem(file, "PT", "PT2");
        using var wb = new XLWorkbook(file);
        foreach (var name in new[] { "PT", "PT2" })
            ((XLPivotTable)wb.Worksheet("P").PivotTables.PivotTable(name)).PivotFields[0].IncludeNewItemsInFilter = includesNewItems;

        using var unchanged = Save(wb);
        AssertSelection(unchanged, selection);
        wb.Worksheet("P").PivotTables.PivotTable(changedTable).ReportFilters.Get("a").AddSelectedValue(3);

        using var saved = Save(wb);
        AssertSelection(saved, selection + ",3");
        foreach (var name in new[] { "PT", "PT2" })
            wb.Worksheet("P").PivotTables.PivotTable(name).PivotCache.Refresh();

        AssertAllSaves(wb, refreshed => AssertSlicer(refreshed, selection + ",3", "1,2,3,4", pivotTables: "PT,PT2"));

        static void AssertSelection(MemoryStream stream, string selectedValues)
        {
            using var document = SpreadsheetDocument.Open(stream, false);
            var sharedItems = GetCacheDefinition(document, "PT").CacheFields!.Elements<CacheField>().First().SharedItems!.ChildElements.Select(item => item.GetAttribute("v", "").Value).ToList();
            var items = GetSlicerCache(document).Descendants<X14.TabularSlicerCacheItem>();
            CollectionAssert.AreEquivalent(selectedValues.Split(','), items.Where(item => item.IsSelected?.Value == true).Select(item => sharedItems[(int)item.Atom!.Value]));
        }
    }

    [Test]
    [Issue("326")]
    public void Failed_save_does_not_change_the_selection_of_the_next_save([Values] bool isFailed, [Values] bool isInPlace, [Values] bool isRefreshed)
    {
        using var file = CreateFile("k", axis: "filter", hasTwoPivotTables: true);
        using var wb = new XLWorkbook(file);
        GetPivotTable(wb).ReportFilters.Single().AddSelectedValue("l");
        if (isFailed)
            FailSave(wb, isInPlace);

        wb.Worksheet("P").PivotTables.PivotTable("PT2").ReportFilters.Single().AddSelectedValue("j");
        if (isRefreshed)
            GetPivotTable(wb).PivotCache.Refresh();

        using var document = SpreadsheetDocument.Open(Save(wb), false);
        var selected = GetSlicerCache(document).Descendants<X14.TabularSlicerCacheItem>().Where(item => item.IsSelected?.Value == true).Select(item => (int)item.Atom!.Value);
        CollectionAssert.AreEquivalent(new[] { 0, 2 }, selected);
    }

    /// <summary>
    /// The failed save can write the new state to the source. The next save must write the old state again.
    /// </summary>
    [Test]
    [Issue("326")]
    public void Change_back_after_a_failed_save_gives_the_old_slicer([Values] bool isInPlace, [Values("filter", "cache", "references")] string change)
    {
        using var file = CreateFile("k", axis: "filter", hasTwoPivotTables: change == "references");
        using var wb = new XLWorkbook(file);
        var pivotTable = GetPivotTable(wb);
        var cache = pivotTable.PivotCache;
        if (change == "filter")
            pivotTable.ReportFilters.Single().AddSelectedValue("l");
        else
            pivotTable.PivotCache = wb.PivotCaches.Add(wb.AddWorksheet("NewData").Cell("A1").InsertData(new object[] { new object[] { "a", "d" }, new object[] { "m", 1 }, new object[] { "k", 2 } }));

        FailSave(wb, isInPlace);
        if (change == "filter")
        {
            pivotTable.ReportFilters.Clear();
            pivotTable.ReportFilters.Add("a").AddSelectedValue("k");
        }
        else
        {
            pivotTable.PivotCache = cache;
        }

        AssertAllSaves(wb, saved =>
        {
            using var document = SpreadsheetDocument.Open(saved, false);
            var references = GetSlicerCache(document).Descendants<X14.SlicerCachePivotTable>().Select(reference => reference.Name!.Value!).Order().ToList();
            CollectionAssert.AreEqual(change == "references" ? new[] { "PT", "PT2" } : ["PT"], references);
            CollectionAssert.AreEquivalent(references, GetTimelineCache(document).Descendants<X15.TimelineCachePivotTable>().Select(reference => reference.Name!.Value));
            var definition = GetSlicerCache(document);
            AssertSlicer(saved, "k", "j,k,l", pivotTables: string.Join(',', definition.Descendants<X14.SlicerCachePivotTable>().Select(reference => reference.Name!.Value)));
        });
    }

    private static readonly TestCaseData[] FailedSaves = new (string Name, Action<XLWorkbook> Before, Action<XLWorkbook> After)[]
    {
        ("slicer", wb => ReplaceHeaders(wb, "x", "d"), wb => ReplaceHeaders(wb, "a", "d")),
        ("timeline", wb => ReplaceHeaders(wb, "a", "y"), wb => ReplaceHeaders(wb, "a", "d")),
        ("slicer and timeline", wb => ReplaceHeaders(wb, "x", "y"), wb => ReplaceHeaders(wb, "a", "d")),
        ("slicer after the timeline", wb => ReplaceHeaders(wb, "x", "y"), wb => ReplaceHeaders(wb, "a", "y")),
        ("no return", wb => ReplaceHeaders(wb, "x", "y"), _ => { }),
        ("different cache", wb => GetPivotTable(wb).PivotCache = wb.PivotCaches.Add(wb.Worksheet("Data").Range("B1:B4")), wb => GetPivotTable(wb).PivotCache = wb.PivotCaches.First()),
        ("pivot table without its slicer", wb => wb.Worksheet("P").PivotTables.Delete("PT"), _ => { })
    }.SelectMany(data => new[] { "before", "after" }.SelectMany(position => new[] { "file", "stream", "new stream" }.SelectMany(target => new[] { 1, 2 }.Select(count =>
        new TestCaseData(data.Before, data.After, position == "before", target, count).SetArgDisplayNames(data.Name, position, target, count.ToString()))))).ToArray();

    /// <summary>
    /// A field can come back after a failed save. The workbook has no model of a slicer, a timeline and their shapes, so a failed save
    /// must not delete them from the source.
    /// </summary>
    [TestCaseSource(nameof(FailedSaves))]
    [Issue("326")]
    public void Failed_save_does_not_change_the_next_file(Action<XLWorkbook> before, Action<XLWorkbook> after, bool isFailingSheetFirst, string target, int count)
    {
        byte[] source;
        using (var file = CreateFile("k"))
            source = file.ToArray();

        CollectionAssert.AreEqual(GetParts(0), GetParts(count));

        List<string> GetParts(int failedSaves)
        {
            var path = Path.Combine(TestContext.CurrentContext.WorkDirectory, Guid.NewGuid() + ".xlsx");
            using var file = new MemoryStream();
            file.Write(source);
            try
            {
                File.WriteAllBytes(path, source);
                using (var wb = target == "file" ? new XLWorkbook(path) : new XLWorkbook(file))
                {
                    var names = wb.DefinedNames.Select(name => name.Name).ToList();
                    CollectionAssert.AreEqual(new[] { "Slicer_a", "First", "NativeTimeline_d", "Last" }, names);
                    before(wb);
                    AddFailingSheet(wb);
                    if (isFailingSheetFirst)
                        wb.Worksheet("Failing").Position = 1;

                    for (var i = 0; i < failedSaves; i++)
                    {
                        Assert.Throws<EmptyTableException>(() =>
                        {
                            if (target == "new stream")
                                Save(wb);
                            else
                                wb.Save(validate: false);
                        });
                        CollectionAssert.AreEqual(names, wb.DefinedNames.Select(name => name.Name));
                    }

                    wb.Worksheet("Failing").Delete();
                    after(wb);
                    wb.Save(validate: true);
                }

                using var archive = target == "file" ? ZipFile.OpenRead(path) : new ZipArchive(file, ZipArchiveMode.Read, leaveOpen: true);
                return ReadParts(archive);
            }
            finally
            {
                File.Delete(path);
            }
        }
    }

    private static readonly TestCaseData[] FailedWrites = new (string Name, Action<XLWorkbook> Before, Action<XLWorkbook> After)[]
    {
        ("slicer and timeline", wb => ReplaceHeaders(wb, "x", "y"), wb => ReplaceHeaders(wb, "a", "d")),
        ("no return", wb => ReplaceHeaders(wb, "x", "y"), _ => { }),
        ("other objects", wb =>
        {
            wb.Worksheet("Other").Delete();
            wb.Worksheet("Old").Cell("A1").GetComment().Delete();
            wb.Worksheet("Old").Tables.Remove("OldTable");
            wb.Worksheet("P").PivotTables.PivotTable("PT").Name = "New";
        }, _ => { }),
        ("other objects after the failed save", _ => { }, wb =>
        {
            wb.Worksheet("Other").Delete();
            wb.Worksheet("Large").Delete();
        })
    }.SelectMany(data => new[] { "source", "damaged source", "fixed source", "read-only source", "other stream", "other fixed stream", "other read-only stream" }.SelectMany(target => new[] { false, true }.SelectMany(isAsync => new[] { 1, 2 }.Select(count =>
        new TestCaseData(data.Before, data.After, target, isAsync, count).SetArgDisplayNames(data.Name, target, isAsync ? "async" : "sync", count.ToString()))))).ToArray();

    /// <summary>
    /// The write to the stream is the last step of a save. If it fails, the workbook must not have the state of a successful save.
    /// </summary>
    [TestCaseSource(nameof(FailedWrites))]
    [Issue("326")]
    public async Task Failed_write_does_not_change_the_next_file(Action<XLWorkbook> before, Action<XLWorkbook> after, string target, bool isAsync, int count)
    {
        byte[] source;
        using (var file = CreateFile("k", hasOtherCache: true))
        using (var wb = new XLWorkbook(file))
        {
            var old = wb.AddWorksheet("Old");
            old.Cell("A1").Value = "h";
            old.Cell("A2").Value = 1;
            old.Cell("A1").CreateComment().AddText("text");
            old.Range("A1:A2").CreateTable("OldTable");
            using var saved = Save(wb);
            source = saved.ToArray();
        }

        CollectionAssert.AreEqual(await GetParts(0), await GetParts(count));

        async Task<List<string>> GetParts(int failedSaves)
        {
            // A damaged source also throws when the save writes the old package again.
            var isDamaged = target == "damaged source";
            using Stream stream = target switch
            {
                "fixed source" => new MemoryStream(source.ToArray()),
                "read-only source" => new MemoryStream(source.ToArray(), writable: false),
                "other fixed stream" => new MemoryStream(new byte[100]),
                "other read-only stream" => new MemoryStream(new byte[100], writable: false),
                _ => new FailingStream()
            };
            var isSource = target.EndsWith("source", StringComparison.Ordinal);
            if (stream is FailingStream && isSource)
                stream.Write(source);

            using var copy = new MemoryStream();
            copy.Write(source);
            using var wb = new XLWorkbook(isSource ? stream : copy);
            before(wb);

            // The new package is larger than the source.
            var random = new Random(1);
            var large = wb.AddWorksheet("Large");
            large.Cell("A1").InsertData(new[] { "h" }.Concat(Enumerable.Range(0, 2000).Select(_ => random.NextInt64().ToString(CultureInfo.InvariantCulture))));
            large.Range("A1:A2001").CreateTable("LargeTable");
            large.Cell("C1").CreateComment().AddText("text");
            var names = wb.DefinedNames.Select(name => name.Name).ToList();
            for (var i = 0; i < failedSaves; i++)
            {
                if (stream is FailingStream failingStream)
                    failingStream.Failures = isDamaged ? 2 : 1;

                var exception = isAsync ? Assert.ThrowsAsync(Is.InstanceOf<Exception>(), () => wb.SaveAsAsync(stream)) : Assert.Throws(Is.InstanceOf<Exception>(), () => wb.SaveAs(stream));
                Assert.IsInstanceOf(stream is FailingStream ? typeof(IOException) : target == "read-only source" && !isAsync ? GetOpenException(stream) : typeof(NotSupportedException), exception);
                CollectionAssert.AreEqual(names, wb.DefinedNames.Select(name => name.Name));
                if (isSource && !isDamaged)
                    CollectionAssert.AreEqual(source, ((MemoryStream)stream).ToArray());

                if (stream is FailingStream workingStream)
                    workingStream.Failures = 0;
            }

            after(wb);
            var result = stream as FailingStream ?? new MemoryStream();
            if (!isSource)
                result.SetLength(0);

            wb.SaveAs(result, validate: true);
            wb.SaveAs(result, validate: true);
            using var archive = new ZipArchive(result, ZipArchiveMode.Read, leaveOpen: true);
            return ReadParts(archive, hasTargets: true);
        }

        static Type GetOpenException(Stream stream)
        {
            return Assert.Throws(Is.InstanceOf<Exception>(), () => SpreadsheetDocument.Open(stream, true).Dispose())!.GetType();
        }
    }

    /// <summary>
    /// A cancelled copy is a failed save.
    /// </summary>
    [Test]
    [Issue("326")]
    public void Cancelled_save_does_not_delete_the_slicer()
    {
        using var file = CreateFile("k");
        using var wb = new XLWorkbook(file);
        ReplaceHeaders(wb, "x", "y");
        using var cancellation = new CancellationTokenSource();
        using var stream = new CancellingStream(cancellation);

        Assert.ThrowsAsync<TaskCanceledException>(() => wb.SaveAsAsync(stream, cancellationToken: cancellation.Token));

        ReplaceHeaders(wb, "a", "d");
        using var saved = Save(wb);
        AssertCacheCount(saved, 1, 1);
    }

    /// <summary>
    /// A stream that cancels the save after the write.
    /// </summary>
    private sealed class CancellingStream(CancellationTokenSource cancellation) : MemoryStream
    {
        public override bool CanSeek => false;

        public override Task FlushAsync(CancellationToken cancellationToken)
        {
            cancellation.Cancel();
            return Task.FromCanceled(cancellationToken);
        }
    }

    /// <summary>
    /// Read all parts except the core properties, because they have the time of the save.
    /// </summary>
    /// <param name="archive">The package.</param>
    /// <param name="hasTargets">Replace each relationship id by its target? A new sheet can get other ids after a failed save.</param>
    private static List<string> ReadParts(ZipArchive archive, bool hasTargets = false)
    {
        return archive.Entries.Where(entry => !entry.FullName.EndsWith(".psmdcp", StringComparison.Ordinal)).Select(ReadPart).Order(StringComparer.Ordinal).ToList();

        // The package can have the relationships and the content types in a different order.
        string ReadPart(ZipArchiveEntry entry)
        {
            var xml = ReadXml(entry);
            var name = entry.FullName;
            if (hasTargets && name.EndsWith(".rels", StringComparison.Ordinal))
            {
                foreach (var relationship in xml.Elements())
                    relationship.SetAttributeValue("Id", relationship.Attribute("Target")!.Value);
            }
            else if (hasTargets && archive.GetEntry(name.Insert(name.LastIndexOf('/') + 1, "_rels/") + ".rels") is { } relationships)
            {
                var targets = ReadXml(relationships).Elements().ToDictionary(element => element.Attribute("Id")!.Value, element => element.Attribute("Target")!.Value);
                foreach (var attribute in xml.Descendants().Attributes().Where(attribute => attribute.Name.NamespaceName == "http://schemas.openxmlformats.org/officeDocument/2006/relationships"))
                    attribute.Value = targets[attribute.Value];
            }

            if (entry.FullName.EndsWith(".rels", StringComparison.Ordinal) || entry.FullName == "[Content_Types].xml")
                xml.ReplaceNodes(xml.Elements().OrderBy(element => element.ToString(), StringComparer.Ordinal).ToList());

            return entry.FullName + ": " + xml;
        }

        static XElement ReadXml(ZipArchiveEntry entry)
        {
            using var stream = entry.Open();
            return XElement.Load(stream);
        }
    }

    [Test]
    [Issue("326")]
    public void Validation_error_of_a_save_in_place_does_not_delete_the_slicer()
    {
        using var file = CreateFile("k");
        using (var document = SpreadsheetDocument.Open(file, true))
            document.WorkbookPart!.Workbook!.AppendChild(new Sheets());

        var content = file.ToArray();
        using var wb = new XLWorkbook(file);
        ReplaceHeaders(wb, "x", "d");

        Assert.Throws<ApplicationException>(() => wb.Save(validate: true));

        CollectionAssert.AreEqual(content, file.ToArray());
        ReplaceHeaders(wb, "a", "d");
        wb.Save(validate: false);
        AssertCacheCount(file, 1, 1);
    }

    [Test]
    [Issue("326")]
    public void Save_in_place_can_make_the_package_shorter()
    {
        using var file = CreateFile("k");
        using (var archive = new ZipArchive(file, ZipArchiveMode.Update, leaveOpen: true))
        using (var writer = new StreamWriter(archive.CreateEntry("unused.txt", CompressionLevel.NoCompression).Open()))
            writer.Write(new string('x', 100_000));

        var length = file.Length;
        using var wb = new XLWorkbook(file);
        ReplaceHeaders(wb, "x", "y");

        wb.Save(validate: true);

        Assert.Less(file.Length, length);
        AssertCacheCount(file, 0, 0);
        wb.Save(validate: true);
        AssertCacheCount(file, 0, 0);
        CollectionAssert.AreEqual(new[] { "First", "Last" }, wb.DefinedNames.Select(name => name.Name));
    }

    [Test]
    [Issue("326")]
    public void Invalid_attributes_of_a_file_have_no_value()
    {
        using var file = CreateFile("k", hasOtherCache: true, otherCacheId: 74);
        using (var document = SpreadsheetDocument.Open(file, true))
        {
            var tabular = GetSlicerCache(document).Descendants<X14.TabularSlicerCache>().Single();
            tabular.SetAttribute(new OpenXmlAttribute("sortOrder", "", "x"));
            tabular.SetAttribute(new OpenXmlAttribute("crossFilter", "", "x"));
            tabular.SetAttribute(new OpenXmlAttribute("pivotCacheId", "", "x"));
            GetTimelineCache(document).TimelineState!.SetAttribute(new OpenXmlAttribute("pivotCacheId", "", "x"));
            foreach (var name in new[] { "PT", "Other" })
                GetCacheDefinition(document, name).Descendants<X14.PivotCacheDefinition>().Single().SetAttribute(new OpenXmlAttribute("pivotCacheId", "", "x"));
        }

        using var wb = new XLWorkbook(file);
        GetPivotTable(wb).PivotCache = wb.Worksheet("Other").PivotTables.Single().PivotCache;

        for (var i = 0; i < 2; i++)
        {
            using var document = SpreadsheetDocument.Open(Save(wb), false);
            var id = GetCacheDefinition(document, "PT").Descendants<X14.PivotCacheDefinition>().Single().PivotCacheId!.Value;
            Assert.AreEqual(id, GetSlicerCache(document).Descendants<X14.TabularSlicerCache>().Single().PivotCacheId!.Value);
            Assert.AreEqual(id, GetTimelineCache(document).TimelineState!.PivotCacheId!.Value);
            Assert.AreEqual(2, GetSlicerCache(document).Descendants<X14.TabularSlicerCacheItem>().Count());
        }
    }

    [Test]
    [Issue("326")]
    public void Field_of_a_deleted_slicer_has_no_kept_filter()
    {
        using var file = CreateFile("k");
        using var wb = new XLWorkbook(file);
        wb.Worksheet("Data").Cell("A1").Value = "x";
        GetPivotTable(wb).PivotCache.Refresh();
        Save(wb);
        wb.Worksheet("Data").Cell("A1").Value = "a";

        GetPivotTable(wb).PivotCache.Refresh();

        using var document = SpreadsheetDocument.Open(Save(wb), false);
        Assert.IsFalse(GetDefinition(document, "PT").Descendants<Item>().Any(item => item.Hidden?.Value == true));
    }

    /// <summary>
    /// Replace the values of the field 'a' by numbers and delete its shared items.
    /// </summary>
    private static void SetNumbersWithoutSharedItems(SpreadsheetDocument document, string pivotTable, params int[] numbers) => SetNumbersWithoutSharedItems(document, pivotTable, 0, numbers);

    private static void SetNumbersWithoutSharedItems(SpreadsheetDocument document, string pivotTable, int fieldIndex, int[] numbers)
    {
        var cache = GetCacheDefinition(document, pivotTable);
        cache.CacheFields!.Elements<CacheField>().ElementAt(fieldIndex).SharedItems = new SharedItems { ContainsSemiMixedTypes = false, ContainsString = false, ContainsNumber = true, ContainsInteger = true, MinValue = numbers.Min(), MaxValue = numbers.Max() };
        var cacheRecords = cache.PivotTableCacheDefinitionPart!.PivotTableCacheRecordsPart!.PivotCacheRecords!;
        while (cacheRecords.ChildElements.Count < numbers.Length)
            cacheRecords.AppendChild(cacheRecords.LastChild!.CloneNode(true));

        cacheRecords.Count = (uint)numbers.Length;
        cache.RecordCount = (uint)numbers.Length;
        foreach (var (record, number) in cacheRecords.Elements<PivotCacheRecord>().Zip(numbers))
            record.ReplaceChild(new NumberItem { Val = number }, record.ChildElements[fieldIndex]);
    }

    /// <summary>
    /// Change the times of the field <c>a</c> to the content of a different writer.
    /// </summary>
    /// <param name="document">The file with the times.</param>
    /// <param name="source">The writer of the file.</param>
    private static void SetSource(SpreadsheetDocument document, string source)
    {
        var cache = GetCacheDefinition(document, "PT");
        var sharedItems = cache.CacheFields!.Elements<CacheField>().First().SharedItems!;
        var records = cache.PivotTableCacheDefinitionPart!.PivotTableCacheRecordsPart!.PivotCacheRecords!.Elements<PivotCacheRecord>().ToList();
        if (source.StartsWith("Excel", StringComparison.Ordinal))
        {
            for (var i = 0; i < records.Count; i++)
                records[i].ReplaceChild(new FieldItem { Val = (uint)i }, records[i].FirstChild!);
        }
        else if (source == "old version")
        {
            foreach (var item in sharedItems.Elements<DateTimeItem>())
                item.Val = item.Val!.Value.AddDays(1);
        }
    }

    private static IXLPivotTable GetPivotTable(XLWorkbook wb) => wb.Worksheet("P").PivotTables.PivotTable("PT");

    /// <summary>
    /// Write new values to the source of the field 'a'.
    /// </summary>
    private static void SetValues(XLWorkbook wb, params XLCellValue[] values)
    {
        var data = wb.Worksheet("Data");
        var lastRow = data.LastRowUsed()!.RowNumber();
        for (var row = lastRow; row > values.Length + 1; row--)
            data.Row(row).Delete();

        for (var row = lastRow; row < values.Length + 1; row++)
            data.Row(row - 1).InsertRowsBelow(1);

        for (var i = 0; i < values.Length; i++)
            data.Cell(i + 2, 1).Value = values[i];
    }

    /// <summary>
    /// Save to a new stream. The workbook reads the stream at the next save, so a test must not close it.
    /// </summary>
    private static MemoryStream Save(XLWorkbook wb) => PackageEditor.Save(wb, validate: false);

    /// <summary>
    /// Do a save that fails, because a table has no data row.
    /// </summary>
    private static void FailSave(XLWorkbook wb, bool isInPlace)
    {
        AddFailingSheet(wb);
        if (isInPlace)
            Assert.Throws<EmptyTableException>(() => wb.Save(validate: false));
        else
            Assert.Throws<EmptyTableException>(() => Save(wb));

        wb.Worksheet("Failing").Delete();
    }

    private static void AddFailingSheet(XLWorkbook wb)
    {
        var failing = wb.AddWorksheet("Failing");
        failing.Cell("A1").InsertData(new[] { "h", "1" });
        failing.Range("A1:A2").CreateTable();
        failing.Row(2).Delete();
    }

    /// <summary>
    /// Give new names to the fields of the slicer and the timeline.
    /// </summary>
    private static void ReplaceHeaders(XLWorkbook wb, string slicerField, string timelineField)
    {
        wb.Worksheet("Data").Cell("A1").Value = slicerField;
        wb.Worksheet("Data").Cell("C1").Value = timelineField;
        GetPivotTable(wb).PivotCache.Refresh();
    }

    /// <summary>
    /// Check a save after failed saves to a new stream and in place. Also check a second save, a save after a load and a save in
    /// place.
    /// </summary>
    private static void AssertAllSaves(XLWorkbook wb, Action<MemoryStream> assert)
    {
        FailSave(wb, isInPlace: false);
        FailSave(wb, isInPlace: true);
        for (var i = 0; i < 2; i++)
        {
            var saved = Save(wb);
            assert(saved);
            using var loaded = new XLWorkbook(saved);
            var savedAfterLoad = Save(loaded);
            assert(savedAfterLoad);
        }

        wb.Save(validate: false);
        var copy = Save(wb);
        assert(copy);
    }

    private static PivotTableDefinition GetDefinition(SpreadsheetDocument document, string name)
    {
        return document.WorkbookPart!.WorksheetParts.SelectMany(part => part.PivotTableParts).Select(part => part.PivotTableDefinition!).Single(table => table.Name == name);
    }

    private static PivotCacheDefinition GetCacheDefinition(SpreadsheetDocument document, string pivotTable)
    {
        return document.WorkbookPart!.WorksheetParts.SelectMany(part => part.PivotTableParts).Single(part => part.PivotTableDefinition!.Name == pivotTable).PivotTableCacheDefinitionPart!.PivotCacheDefinition!;
    }

    private static X14.SlicerCacheDefinition GetSlicerCache(SpreadsheetDocument document) => document.WorkbookPart!.GetPartsOfType<SlicerCachePart>().Single().SlicerCacheDefinition!;

    private static X15.TimelineCacheDefinition GetTimelineCache(SpreadsheetDocument document) => document.WorkbookPart!.GetPartsOfType<TimeLineCachePart>().Single().TimelineCacheDefinition!;

    private static uint ReadTimelinePivotCacheId(MemoryStream file)
    {
        using var document = SpreadsheetDocument.Open(file, false);
        return GetTimelineCache(document).TimelineState!.PivotCacheId!.Value;
    }

    private static List<string> ReadSlicerParts(MemoryStream file)
    {
        using var document = SpreadsheetDocument.Open(file, false);
        return [GetSlicerCache(document).OuterXml, GetTimelineCache(document).OuterXml];
    }

    private static List<(int Index, bool? NoData)> ReadItems(MemoryStream file)
    {
        using var document = SpreadsheetDocument.Open(file, false);
        return GetSlicerCache(document).Descendants<X14.TabularSlicerCacheItem>().Select(item => ((int)item.Atom!.Value, item.NonDisplay?.Value)).ToList();
    }

    private static void AssertCacheCount(MemoryStream file, int slicers, int timelines)
    {
        using var document = SpreadsheetDocument.Open(file, false);
        var workbookPart = document.WorkbookPart!;
        Assert.AreEqual(slicers, workbookPart.GetPartsOfType<SlicerCachePart>().Count());
        Assert.AreEqual(slicers, workbookPart.Workbook!.Descendants<X14.SlicerCache>().Count());
        Assert.AreEqual(slicers, workbookPart.WorksheetParts.SelectMany(part => part.SlicersParts).Count());
        Assert.AreEqual(timelines, workbookPart.GetPartsOfType<TimeLineCachePart>().Count());
        Assert.AreEqual(timelines, workbookPart.WorksheetParts.SelectMany(part => part.TimeLineParts).Count());
    }

    /// <summary>
    /// Check the selected values and all values of the slicer, and the visible values of its pivot tables. The slicer and its pivot
    /// tables must have the same cache.
    /// </summary>
    private static void AssertSlicer(MemoryStream file, string selectedValues, string values, uint? expectedCacheId = null, string pivotTables = "PT")
    {
        using var document = SpreadsheetDocument.Open(file, false);
        var definition = GetSlicerCache(document);
        var tabular = definition.Descendants<X14.TabularSlicerCache>().Single();
        CollectionAssert.AreEqual(pivotTables.Split(','), definition.Descendants<X14.SlicerCachePivotTable>().Select(reference => reference.Name!.Value));
        var items = tabular.Descendants<X14.TabularSlicerCacheItem>().ToList();
        CollectionAssert.AllItemsAreUnique(items.Select(item => item.Atom!.Value));
        Assert.AreEqual(items.Count, tabular.TabularSlicerCacheItems!.Count!.Value);
        foreach (var name in pivotTables.Split(','))
        {
            var cache = GetCacheDefinition(document, name);
            AssertPivotCacheId(document, cache, tabular.PivotCacheId!.Value, expectedCacheId);
            var field = cache.CacheFields!.Elements<CacheField>().ToList().FindIndex(cacheField => cacheField.Name == definition.SourceName);
            var sharedItems = cache.CacheFields!.Elements<CacheField>().ElementAt(field).SharedItems!.ChildElements.Select(GetText).ToList();
            AssertValues(values, items.Select(item => sharedItems[(int)item.Atom!.Value]));
            AssertValues(selectedValues, items.Where(item => item.IsSelected?.Value == true).Select(item => sharedItems[(int)item.Atom!.Value]));

            var pivotTable = GetDefinition(document, name);
            var pivotField = pivotTable.PivotFields!.Elements<PivotField>().ElementAt(field);
            var pivotItems = pivotField.Items?.Elements<Item>().ToList() ?? [];
            CollectionAssert.AllItemsAreUnique(pivotItems.Select(item => item.Index?.Value));
            if (pivotField.Axis is not null)
                CollectionAssert.AreEquivalent(Enumerable.Range(0, sharedItems.Count), pivotItems.Where(item => item.Index is not null).Select(item => (int)item.Index!.Value));

            if (pivotTable.PageFields?.Elements<PageField>().SingleOrDefault(page => page.Field!.Value == field)?.Item?.Value is { } page && pivotField.MultipleItemSelectionAllowed?.Value != true)
            {
                Assert.IsTrue(pivotItems.All(item => item.Hidden?.Value != true));
                AssertValues(selectedValues, [sharedItems[(int)pivotItems[(int)page].Index!.Value]]);
            }
            else
            {
                var hiddenItems = pivotItems.Where(item => item.Hidden?.Value == true).Select(item => (int)item.Index!.Value).ToList();
                AssertValues(selectedValues, sharedItems.Where((_, index) => !hiddenItems.Contains(index)));
            }
        }

        AssertValid(document);

        static void AssertValues(string expected, IEnumerable<string> actual)
        {
            CollectionAssert.AreEqual(expected.Split(',').Order(StringComparer.Ordinal), actual.Order(StringComparer.Ordinal));
        }

        static string GetText(OpenXmlElement item) => item switch
        {
            MissingItem => "",
            BooleanItem { Val.Value: var value } => value ? "TRUE" : "FALSE",
            _ => item.GetAttribute("v", "").Value!
        };
    }

    private static void AssertTimeline(MemoryStream file, bool isFiltered, uint? expectedCacheId = null, string pivotTables = "PT")
    {
        using var document = SpreadsheetDocument.Open(file, false);
        var definition = GetTimelineCache(document);
        CollectionAssert.AreEqual(pivotTables.Split(','), definition.Descendants<X15.TimelineCachePivotTable>().Select(reference => reference.Name!.Value));
        foreach (var name in pivotTables.Split(','))
        {
            var cache = GetCacheDefinition(document, name);
            AssertPivotCacheId(document, cache, definition.TimelineState!.PivotCacheId!.Value, expectedCacheId);
            var filters = GetDefinition(document, name).GetFirstChild<PivotFilters>()?.Elements<PivotFilter>().ToList() ?? [];
            Assert.AreEqual(isFiltered ? 1 : 0, filters.Count);
            foreach (var filter in filters)
            {
                Assert.AreEqual(definition.SourceName!.Value, cache.CacheFields!.Elements<CacheField>().ElementAt((int)filter.Field!.Value).Name!.Value);
                CollectionAssert.AreEqual(new[] { "45292", "45323" }, filter.Descendants<CustomFilter>().Select(customFilter => customFilter.Val!.Value));
            }
        }

        AssertValid(document);
    }

    private static void AssertPivotCacheId(SpreadsheetDocument document, PivotCacheDefinition cache, uint slicerCacheId, uint? expectedCacheId)
    {
        var id = cache.Descendants<X14.PivotCacheDefinition>().Single().PivotCacheId!.Value;
        Assert.AreEqual(id, slicerCacheId);
        Assert.AreNotEqual(0, id);
        if (expectedCacheId is not null)
            Assert.AreEqual(expectedCacheId, id);

        var ids = document.WorkbookPart!.PivotTableCacheDefinitionParts.SelectMany(part => part.PivotCacheDefinition!.Descendants<X14.PivotCacheDefinition>()).Select(extension => extension.PivotCacheId?.Value).Where(value => value > 0);
        CollectionAssert.AllItemsAreUnique(ids);
    }

    private static void AssertValid(SpreadsheetDocument document)
    {
        CollectionAssert.IsEmpty(new OpenXmlValidator(FileFormatVersions.Office2013).Validate(document).Select(error => error.Path?.XPath + ": " + error.Description));
    }

    /// <summary>
    /// Creates a file with a pivot table <c>PT</c>, a slicer of the field <c>a</c> and a timeline of the field <c>d</c>.
    /// </summary>
    /// <param name="selection">The selected values of the slicer.</param>
    /// <param name="fieldValues">The values of the field <c>a</c>.</param>
    /// <param name="axis">The axis of the field <c>a</c>: <c>row</c>, <c>column</c>, <c>filter</c> or <c>none</c>.</param>
    /// <param name="hasPivotFilter">
    /// Does the pivot table have the filter of the slicer? If not, only the slicer has it, for example in a file of a different program.
    /// </param>
    /// <param name="hasTimelineFilter">Does the pivot table have a filter for the timeline?</param>
    /// <param name="hasTwoPivotTables">Do the slicer and the timeline have a second pivot table <c>PT2</c>?</param>
    /// <param name="hasOtherCache">Has the file a pivot table <c>Other</c> without a slicer and with a different cache?</param>
    /// <param name="otherCacheId">The id in the extension list of the cache of <c>Other</c>.</param>
    /// <summary>
    /// Change the field <c>a</c>. The records have the value of its last item, but the field has no shared item for it.
    /// </summary>
    private static void RemoveLastSharedItem(MemoryStream file, params string[] pivotTables)
    {
        using var document = SpreadsheetDocument.Open(file, true);
        var cache = GetCacheDefinition(document, "PT");
        var sharedItems = cache.CacheFields!.Elements<CacheField>().First().SharedItems!;
        var index = (uint)sharedItems.ChildElements.Count - 1;
        sharedItems.LastChild!.Remove();
        sharedItems.Count = index;
        var record = cache.PivotTableCacheDefinitionPart!.PivotTableCacheRecordsPart!.PivotCacheRecords!.Elements<PivotCacheRecord>().Last();
        record.ReplaceChild(new NumberItem { Val = 3 }, record.FirstChild!);
        GetSlicerCache(document).Descendants<X14.TabularSlicerCacheItem>().Last().Remove();
        GetSlicerCache(document).Descendants<X14.TabularSlicerCacheItems>().Single().Count = index;
        foreach (var pivotTable in pivotTables)
        {
            foreach (var item in GetDefinition(document, pivotTable).PivotFields!.Elements<PivotField>().First().Descendants<Item>().Where(item => item.Index?.Value == index).ToList())
            {
                ((Items)item.Parent!).Count = index + 1;
                item.Remove();
            }
        }
    }

    private static MemoryStream CreateFile(
        string selection,
        string[] fieldValues = null,
        string axis = "row",
        bool hasPivotFilter = true,
        bool hasTimelineFilter = true,
        bool hasTwoPivotTables = false,
        bool hasOtherCache = false,
        uint? otherCacheId = null)
    {
        fieldValues ??= ["k", "j", "l"];
        var file = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var data = wb.AddWorksheet("Data");
            data.Cell("A1").InsertData(new[] { "a" });
            data.Cell("B1").InsertData(new[] { "v" });
            data.Cell("C1").InsertData(new[] { "d" });
            for (var i = 0; i < fieldValues.Length; i++)
            {
                data.Cell(i + 2, 1).Value = int.TryParse(fieldValues[i], out var number) ? number : TimeSpan.TryParse(fieldValues[i], CultureInfo.InvariantCulture, out var time) ? time : fieldValues[i];
                data.Cell(i + 2, 2).Value = i;
                data.Cell(i + 2, 3).Value = new DateTime(2024, i + 1, 1);
            }

            var pivotSheet = wb.AddWorksheet("P");
            var cache = wb.PivotCaches.Add(data.Range(1, 1, fieldValues.Length + 1, 3));
            foreach (var (name, cell) in new[] { ("PT", "A5"), ("PT2", "K5") }.Take(hasTwoPivotTables ? 2 : 1))
            {
                var pivotTable = pivotSheet.PivotTables.Add(name, pivotSheet.Cell(cell), cache);
                pivotTable.RowLabels.Add("d");
                pivotTable.Values.Add("v");
                var fields = axis switch { "row" => pivotTable.RowLabels, "column" => pivotTable.ColumnLabels, "filter" => pivotTable.ReportFilters, _ => null };
                fields?.Add("a");
            }

            if (hasOtherCache)
            {
                var other = wb.AddWorksheet("Other");
                var range = other.Cell("F1").InsertData(new object[] { new object[] { "a", "d" }, new object[] { "k", 1 }, new object[] { "z", 2 } });
                other.PivotTables.Add("Other", other.Cell("A1"), range).RowLabels.Add("d");
            }

            // Excel makes a defined name for each slicer cache and each timeline cache.
            foreach (var (name, formula) in new[] { ("Slicer_a", "#N/A"), ("First", "1"), ("NativeTimeline_d", "#N/A"), ("Last", "2") })
                wb.DefinedNames.Add(name, formula);

            wb.SaveAs(file, validate: true);
        }

        using (var document = SpreadsheetDocument.Open(file, true))
        {
            var workbookPart = document.WorkbookPart!;
            var workbook = workbookPart.Workbook!;
            AddExtension(GetCacheDefinition(document, "PT"), new X14.PivotCacheDefinition { PivotCacheId = FirstCacheId });
            if (otherCacheId is not null)
                AddExtension(GetCacheDefinition(document, "Other"), new X14.PivotCacheDefinition { PivotCacheId = otherCacheId == 0 ? null : otherCacheId });

            var selectedValues = selection.Split(',');
            var names = hasTwoPivotTables ? new[] { "PT", "PT2" } : ["PT"];
            foreach (var name in names)
            {
                var pivotTable = GetDefinition(document, name);
                var pivotField = pivotTable.PivotFields!.Elements<PivotField>().First();
                if (hasPivotFilter && selectedValues.Length < fieldValues.Length)
                {
                    pivotField.Items = new Items(fieldValues.Select((value, index) => new Item { Index = (uint)index, Hidden = selectedValues.Contains(value) || (axis == "filter" && selectedValues.Length == 1) ? null : true })
                        .Append(new Item { ItemType = ItemValues.Default })) { Count = (uint)fieldValues.Length + 1 };
                    pivotField.DefaultSubtotal = null;
                    if (axis == "filter" && selectedValues.Length == 1)
                        pivotTable.PageFields!.Elements<PageField>().Single().Item = (uint)Array.IndexOf(fieldValues, selection);
                    else if (axis == "filter")
                        pivotField.MultipleItemSelectionAllowed = true;
                }

                if (hasTimelineFilter)
                {
                    pivotTable.InsertAfter(new PivotFilters(new PivotFilter(
                        new AutoFilter(new FilterColumn(new CustomFilters(
                            new CustomFilter { Operator = FilterOperatorValues.GreaterThanOrEqual, Val = "45292" },
                            new CustomFilter { Operator = FilterOperatorValues.LessThanOrEqual, Val = "45323" }) { And = true }) { ColumnId = 0 }) { Reference = "A1" })
                    { Field = 2, Type = PivotFilterValues.DateBetween, EvaluationOrder = -1, Id = 1 }) { Count = 1 }, pivotTable.GetFirstChild<PivotTableStyle>());
                }
            }

            var sheetId = workbook.Sheets!.Elements<Sheet>().Single(sheet => sheet.Name == "P").SheetId!.Value;
            var slicerCachePart = workbookPart.AddNewPart<SlicerCachePart>();
            slicerCachePart.SlicerCacheDefinition = new X14.SlicerCacheDefinition(
                new X14.SlicerCachePivotTables(names.Select(name => new X14.SlicerCachePivotTable { TabId = sheetId, Name = name })),
                new X14.SlicerCacheData(new X14.TabularSlicerCache(new X14.TabularSlicerCacheItems(
                    fieldValues.Select((value, index) => new X14.TabularSlicerCacheItem { Atom = (uint)index, IsSelected = selectedValues.Contains(value) ? true : null })) { Count = (uint)fieldValues.Length }) { PivotCacheId = FirstCacheId }))
            { Name = "Slicer_a", SourceName = "a" };
            var timelineCachePart = workbookPart.AddNewPart<TimeLineCachePart>();
            timelineCachePart.TimelineCacheDefinition = new X15.TimelineCacheDefinition(
                new X15.TimelineCachePivotTables(names.Select(name => new X15.TimelineCachePivotTable { TabId = sheetId, Name = name })),
                new X15.TimelineState(
                    new X15.SelectionTimelineRange { StartDate = new DateTime(2024, 1, 1), EndDate = new DateTime(2024, 2, 1) },
                    new X15.BoundsTimelineRange { StartDate = new DateTime(2024, 1, 1), EndDate = new DateTime(2025, 1, 1) })
                { MinimalRefreshVersion = 6, LastRefreshVersion = 6, PivotCacheId = FirstCacheId, FilterType = PivotFilterValues.DateBetween })
            { Name = "NativeTimeline_d", SourceName = "d" };
            workbook.AppendChild(new WorkbookExtensionList(
                new WorkbookExtension(new X14.SlicerCaches(new X14.SlicerCache { Id = workbookPart.GetIdOfPart(slicerCachePart) })) { Uri = "{BBE1A952-AA13-448e-AADC-164F8A28A991}" },
                new WorkbookExtension(new X15.TimelineCacheReferences(new X15.TimelineCacheReference { Id = workbookPart.GetIdOfPart(timelineCachePart) })) { Uri = "{D0CA8CA8-9F24-4464-BF8E-62219DCF47F9}" }));

            var worksheetPart = workbookPart.WorksheetParts.Single(part => part.PivotTableParts.Any(table => table.PivotTableDefinition!.Name == "PT"));
            var slicersPart = worksheetPart.AddNewPart<SlicersPart>();
            slicersPart.Slicers = new X14.Slicers(new X14.Slicer { Name = "a", Cache = "Slicer_a", RowHeight = 241300 });
            var timelinePart = worksheetPart.AddNewPart<TimeLinePart>();
            timelinePart.Timelines = new X15.Timelines(new X15.Timeline { Name = "d", Cache = "NativeTimeline_d", Caption = "d", Level = 2, SelectionLevel = 2 });
            worksheetPart.Worksheet!.AppendChild(new WorksheetExtensionList(
                new WorksheetExtension(new X14.SlicerList(new X14.SlicerRef { Id = worksheetPart.GetIdOfPart(slicersPart) })) { Uri = "{3A4CF648-6AED-40f4-86FF-DC5316D8AED3}" },
                new WorksheetExtension(new X15.TimelineReferences(new X15.TimelineReference { Id = worksheetPart.GetIdOfPart(timelinePart) })) { Uri = "{7E03D99C-DC04-49d9-9315-930204A7B6E9}" }));
            if (selection.Length > 0)
                AssertValid(document);
        }

        return file;

        static void AddExtension(PivotCacheDefinition cache, X14.PivotCacheDefinition extension)
        {
            cache.AppendChild(new PivotCacheDefinitionExtensionList(new PivotCacheDefinitionExtension(extension) { Uri = "{725AE2AE-9491-48be-B2B4-4EB974FC3084}" }));
        }
    }
}
