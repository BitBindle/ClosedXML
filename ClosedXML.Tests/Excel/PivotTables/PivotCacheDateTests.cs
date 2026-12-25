using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Xml.Linq;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.PivotTables;

/// <summary>
/// A pivot cache has a date or a time of a cell as the date 1899-12-30 plus the number of the cell. The file
/// <c>VariousDataTypesInTableColumns</c> of Excel shows this rule.
/// </summary>
[TestFixture]
internal class PivotCacheDateTests
{
    private static readonly XNamespace Main = PackageEditor.Main;

    private static readonly TestCaseData[] Values = new (string Name, XLCellValue Value, string PivotDate)[]
    {
        ("time", new TimeSpan(14, 30, 0), "1899-12-30T14:30:00"),
        ("midnight", TimeSpan.Zero, "1899-12-30T00:00:00"),
        ("duration of one day", TimeSpan.FromDays(1), "1899-12-31T00:00:00"),
        ("duration of 38:30", new TimeSpan(38, 30, 0), "1899-12-31T14:30:00"),
        ("duration of 60 days", TimeSpan.FromDays(60), "1900-02-28T00:00:00"),
        ("duration of 61 days", TimeSpan.FromDays(61), "1900-03-01T00:00:00"),
        ("negative duration", TimeSpan.FromHours(-6), "1899-12-29T18:00:00"),
        ("date below one", new DateTime(1899, 12, 31, 14, 30, 0), "1899-12-30T14:30:00"),
        ("first date", new DateTime(1900, 1, 1), "1899-12-31T00:00:00"),
        ("date in January", new DateTime(1900, 1, 5), "1900-01-04T00:00:00"),
        ("last day of February", new DateTime(1900, 2, 28), "1900-02-27T00:00:00"),
        ("first day of March", new DateTime(1900, 3, 1), "1900-03-01T00:00:00"),
        ("date with a time", new DateTime(2024, 5, 6, 7, 8, 9), "2024-05-06T07:08:09")
    }.Select(data => new TestCaseData(data.Value, data.PivotDate).SetArgDisplayNames(data.Name)).ToArray();

    [TestCaseSource(nameof(Values))]
    [Issue("326")]
    public void Shared_items_and_records_have_the_date_of_the_number(XLCellValue value, string pivotDate)
    {
        foreach (var uses1904DateSystem in new[] { false, true })
        {
            using var wb = CreateWorkbook(value);
            wb.Use1904DateSystem = uses1904DateSystem;
            using var file = PackageEditor.Save(wb);
            AssertDates(file, pivotDate);

            using var loaded = new XLWorkbook(file);
            using var savedAfterLoad = PackageEditor.Save(loaded);
            AssertDates(savedAfterLoad, pivotDate);

            // The 1904 date system has no numbers for earlier dates.
            if (uses1904DateSystem && value.IsDateTime && value.GetDateTime().Year < 1904)
                continue;

            GetFilter(loaded).AddSelectedValue(value);
            GetPivotTable(loaded).PivotCache.Refresh();
            GetFilter(loaded).AddSelectedValue(value);
            using var savedAfterRefresh = PackageEditor.Save(loaded);
            AssertDates(savedAfterRefresh, pivotDate);
        }
    }

    [Test]
    [Issue("326")]
    public void Date_and_time_with_the_same_number_are_one_item()
    {
        using var wb = CreateWorkbook(new TimeSpan(14, 30, 0), new DateTime(1899, 12, 31, 14, 30, 0));

        using var file = PackageEditor.Save(wb);

        CollectionAssert.AreEqual(new[] { "1899-12-30T14:30:00" }, ReadSharedItems(file, 0));
        CollectionAssert.AreEqual(new[] { "1899-12-30T14:30:00", "1899-12-30T14:30:00" }, ReadRecords(file, 0));
    }

    /// <summary>
    /// The time of the cell, the same number as a date and the date of the file select the same item.
    /// </summary>
    [Test]
    [Issue("326")]
    public void Filter_accepts_a_time_and_both_dates([Values] bool isLoaded)
    {
        foreach (var value in new XLCellValue[] { new TimeSpan(14, 30, 0), new DateTime(1899, 12, 31, 14, 30, 0), new DateTime(1899, 12, 30, 14, 30, 0) })
        {
            using var wb = CreateWorkbook(new TimeSpan(8, 0, 0), new TimeSpan(14, 30, 0));
            using var file = PackageEditor.Save(wb);
            using var loaded = new XLWorkbook(file);
            var filter = GetFilter(isLoaded ? loaded : wb);

            filter.AddSelectedValue(value);

            Assert.AreEqual((XLCellValue)new DateTime(1899, 12, 31, 14, 30, 0), filter.SelectedValues.Single());
            Assert.Throws<ArgumentException>(() => filter.AddSelectedValue(new TimeSpan(38, 30, 0)));
            Assert.Throws<ArgumentException>(() => filter.AddSelectedValue(new TimeSpan(9, 0, 0)));
        }
    }

    /// <summary>
    /// A record without a shared item gets the date of the record.
    /// </summary>
    [Test]
    [Issue("326")]
    public void Filter_accepts_a_time_of_a_record_without_a_shared_item()
    {
        using var wb = CreateWorkbook(new TimeSpan(8, 0, 0), new TimeSpan(14, 30, 0));
        using var file = PackageEditor.Save(wb);
        PackageEditor.Edit(file, "pivotCache/pivotCacheDefinition1.xml", xml =>
        {
            var definition = XElement.Parse(xml);
            definition.Descendants(Main + "sharedItems").First().RemoveNodes();
            return definition.ToString();
        });
        PackageEditor.Edit(file, "xl/pivotTables/pivotTable.xml", xml =>
        {
            var definition = XElement.Parse(xml);
            definition.Descendants(Main + "item").Where(item => item.Attribute("x") is not null).Remove();
            return definition.ToString();
        });
        using var loaded = new XLWorkbook(file);

        GetFilter(loaded).AddSelectedValue(new DateTime(1899, 12, 30, 14, 30, 0));

        using var saved = PackageEditor.Save(loaded, validate: false);
        CollectionAssert.AreEqual(new[] { "1899-12-30T14:30:00" }, ReadSharedItems(saved, 0));
    }

    /// <summary>
    /// The version before the common rule wrote each shared item before 1900-03-01 one day too late. It wrote the records of times
    /// correctly, and the records of dates one day too late.
    /// </summary>
    [Test]
    [Issue("326")]
    public void File_of_an_old_version_has_the_same_values_after_a_refresh([Values] bool isSavedBetween)
    {
        using var file = OpenOldFile();
        using var wb = new XLWorkbook(file);
        var time = GetPivotTable(wb).RowLabels.Get("time");
        var date = GetPivotTable(wb).ColumnLabels.Get("date");
        time.StyleFormats.DataValuesFormat.AndWith(time, value => value == new DateTime(1900, 1, 1, 14, 30, 0)).Style.Font.Bold = true;
        date.StyleFormats.DataValuesFormat.AndWith(date, value => value == new DateTime(2024, 1, 1)).Style.Font.Italic = true;
        AssertItems(wb, "time", new(1899, 12, 31, 14, 30, 0), new(1900, 1, 1, 14, 30, 0), new(1899, 12, 31, 8, 0, 0));
        AssertItems(wb, "mixed", new(1899, 12, 31, 14, 30, 0), new(1900, 1, 5), new(2024, 1, 1));
        using var saved = PackageEditor.Save(wb);
        AssertCorrectedFile(saved);
        using var loaded = new XLWorkbook(saved);
        var workbook = isSavedBetween ? loaded : wb;
        workbook.Worksheet("Data").Range("A2:D4").Sort("D DESC");

        GetPivotTable(workbook).PivotCache.Refresh();

        using var refreshed = PackageEditor.Save(workbook);
        AssertCorrectedFile(refreshed);
        CollectionAssert.AreEqual(new[] { "1899-12-30T08:00:00", "1899-12-31T14:30:00", "1899-12-30T14:30:00" }, ReadSharedItems(refreshed, 0));
        CollectionAssert.AreEquivalent(new[] { "1900-01-04T00:00:00", "1900-02-27T00:00:00", "2024-01-01T00:00:00" }, ReadSharedItems(refreshed, 1));
        Assert.AreEqual(ReadRecords(refreshed, 1), ReadSharedItems(refreshed, 1));
        CollectionAssert.AreEqual(new[] { "0:1", "1:0" }, ReadFormats(refreshed));

        static void AssertCorrectedFile(MemoryStream file)
        {
            foreach (var field in new[] { 0, 2 })
            {
                CollectionAssert.IsSubsetOf(new[] { "1899-12-30T14:30:00" }, ReadSharedItems(file, field));
                CollectionAssert.AreEqual(ReadRecords(file, field), ReadSharedItems(file, field));
            }

            CollectionAssert.Contains(ReadSharedItems(file, 2), "1900-01-04T00:00:00");
        }
    }

    /// <summary>
    /// Excel writes no shared items for a field without an axis. Only shared items of ClosedXML can be one day too late.
    /// </summary>
    [Test]
    [Issue("326")]
    public void Filter_does_not_use_the_next_day_for_a_field_without_shared_items()
    {
        using var wb = CreateWorkbook(new DateTime(1900, 1, 2));
        using var file = PackageEditor.Save(wb);
        PackageEditor.Edit(file, "pivotCache/pivotCacheDefinition1.xml", xml =>
        {
            var definition = XElement.Parse(xml);
            definition.Descendants(Main + "sharedItems").First().RemoveNodes();
            return definition.ToString();
        });
        PackageEditor.Edit(file, "xl/pivotTables/pivotTable.xml", xml =>
        {
            var definition = XElement.Parse(xml);
            definition.Descendants(Main + "item").Where(item => item.Attribute("x") is not null).Remove();
            return definition.ToString();
        });
        using var loaded = new XLWorkbook(file);

        Assert.Throws<ArgumentException>(() => GetFilter(loaded).AddSelectedValue(new DateTime(1900, 1, 1)));

        GetFilter(loaded).AddSelectedValue(new DateTime(1900, 1, 2));
        Assert.AreEqual((XLCellValue)new DateTime(1900, 1, 2), GetFilter(loaded).SelectedValues.Single());
    }

    /// <summary>
    /// The corrected dates also change the first and the last date of the field.
    /// </summary>
    [Test]
    [Issue("326")]
    public void File_of_an_old_version_gets_the_correct_last_date()
    {
        using var wb = CreateWorkbook(new TimeSpan(14, 30, 0), new DateTime(1900, 1, 5));
        using var file = PackageEditor.Save(wb);
        PackageEditor.Edit(file, "pivotCache/pivotCacheDefinition1.xml", xml => xml.Replace("<x:d v=\"1899-12-30T14:30:00\"", "<x:d v=\"1899-12-31T14:30:00\"").Replace("1900-01-04", "1900-01-05"));
        PackageEditor.Edit(file, "pivotCache/pivotCacheRecords1.xml", xml => xml.Replace("1900-01-04", "1900-01-05"));
        using var loaded = new XLWorkbook(file);

        using var saved = PackageEditor.Save(loaded);

        CollectionAssert.AreEqual(new[] { "1899-12-30T14:30:00", "1900-01-04T00:00:00" }, ReadSharedItems(saved, 0));
        CollectionAssert.AreEqual(new[] { "1899-12-30T14:30:00", "1900-01-04T00:00:00" }, ReadRecords(saved, 0));
        var sharedItems = PackageEditor.Read(saved, "pivotCache/pivotCacheDefinition1.xml").Descendants(Main + "sharedItems").First();
        Assert.AreEqual("1899-12-30T14:30:00", sharedItems.Attribute("minDate")!.Value);
        Assert.AreEqual("1900-01-04T00:00:00", sharedItems.Attribute("maxDate")!.Value);
    }

    /// <summary>
    /// The file has a date one day too late, and no record shows this. The selection must still find the date of the cell.
    /// </summary>
    [Test]
    [Issue("326")]
    public void Filter_accepts_a_date_of_an_old_version([Values] bool isRefreshed)
    {
        using var file = OpenOldFile();
        using var wb = new XLWorkbook(file);
        if (isRefreshed)
            GetPivotTable(wb).PivotCache.Refresh();

        GetPivotTable(wb).ColumnLabels.Clear();
        var filter = GetPivotTable(wb).ReportFilters.Add("date");

        filter.AddSelectedValue(new DateTime(1900, 1, 5));

        Assert.AreEqual(1, filter.SelectedValues.Count);
        Assert.Throws<ArgumentException>(() => filter.AddSelectedValue(new DateTime(1900, 1, 3)));
    }

    /// <summary>
    /// The pivot cache has no day 1900-02-29, but the number 60 of a cell means this day.
    /// </summary>
    [Test]
    [Issue("326")]
    public void Number_60_with_a_date_format_has_a_date_in_the_pivot_cache()
    {
        using var wb = CreateWorkbook(60);
        wb.Worksheet("Data").Cell("A2").Style.NumberFormat.Format = "yyyy-mm-dd";
        using var file = PackageEditor.Save(wb);
        using var loaded = new XLWorkbook(file);

        GetPivotTable(loaded).PivotCache.Refresh();

        Assert.AreEqual(60, GetSharedItems(loaded, "a").Single().GetUnifiedNumber());
        Assert.AreEqual(new DateTime(1900, 2, 28), XLPivotCacheValue.ToPivotDate(GetSharedItems(loaded, "a").Single()));
    }

    [Test]
    [Issue("326")]
    public void File_can_have_the_first_date()
    {
        using var wb = CreateWorkbook(new TimeSpan(14, 30, 0));
        using var file = PackageEditor.Save(wb);
        PackageEditor.Edit(file, "pivotCache/pivotCacheDefinition1.xml", xml => xml.Replace("1899-12-30T14:30:00", "0001-01-01T00:00:00"));
        PackageEditor.Edit(file, "pivotCache/pivotCacheRecords1.xml", xml => xml.Replace("1899-12-30T14:30:00", "0001-01-01T00:00:00"));
        using var loaded = new XLWorkbook(file);
        using var saved = PackageEditor.Save(loaded);
        CollectionAssert.AreEqual(new[] { "0001-01-01T00:00:00" }, ReadSharedItems(saved, 0));

        GetPivotTable(loaded).PivotCache.Refresh();

        using var refreshed = PackageEditor.Save(loaded);
        CollectionAssert.AreEqual(new[] { "1899-12-30T14:30:00" }, ReadSharedItems(refreshed, 0));
    }

    private static XLWorkbook CreateWorkbook(params XLCellValue[] values)
    {
        var wb = new XLWorkbook();
        var data = wb.AddWorksheet("Data");
        data.Cell("A1").Value = "a";
        data.Cell("B1").Value = "v";
        for (var i = 0; i < values.Length; i++)
        {
            data.Cell(i + 2, 1).Value = values[i];
            data.Cell(i + 2, 2).Value = i;
        }

        var sheet = wb.AddWorksheet("P");
        var pivotTable = sheet.PivotTables.Add("PT", sheet.Cell("A5"), data.Range(1, 1, values.Length + 1, 2));
        pivotTable.ReportFilters.Add("a");
        pivotTable.Values.Add("v");
        return wb;
    }

    private static MemoryStream OpenOldFile()
    {
        var file = new MemoryStream();
        using var resource = TestHelper.GetStreamFromResource(TestHelper.GetResourcePath(@"Other\PivotTableReferenceFiles\DatesOfOldVersion\input.xlsx"));
        resource.CopyTo(file);
        return file;
    }

    private static IXLPivotTable GetPivotTable(XLWorkbook wb) => wb.Worksheet("P").PivotTables.PivotTable("PT");

    private static IXLPivotField GetFilter(XLWorkbook wb) => GetPivotTable(wb).ReportFilters.Get("a");

    private static List<XLCellValue> GetSharedItems(XLWorkbook wb, string field)
    {
        var cache = (XLPivotCache)GetPivotTable(wb).PivotCache;
        Assert.IsTrue(cache.TryGetFieldIndex(field, out var index));
        return cache.GetFieldSharedItems(index).GetCellValues().ToList();
    }

    private static void AssertItems(XLWorkbook wb, string field, params DateTime[] dates)
    {
        CollectionAssert.AreEqual(dates, GetSharedItems(wb, field).Select(value => value.GetDateTime()));
    }

    private static void AssertDates(MemoryStream file, string pivotDate)
    {
        CollectionAssert.AreEqual(new[] { pivotDate }, ReadSharedItems(file, 0));
        CollectionAssert.AreEqual(new[] { pivotDate }, ReadRecords(file, 0));
        var sharedItems = PackageEditor.Read(file, "pivotCache/pivotCacheDefinition1.xml").Descendants(Main + "sharedItems").First();
        Assert.AreEqual(pivotDate, sharedItems.Attribute("minDate")!.Value);
        Assert.AreEqual(pivotDate, sharedItems.Attribute("maxDate")!.Value);
    }

    private static List<string> ReadSharedItems(MemoryStream file, int field)
    {
        return PackageEditor.Read(file, "pivotCache/pivotCacheDefinition1.xml").Descendants(Main + "sharedItems").ElementAt(field).Elements().Select(item => item.Attribute("v")!.Value).ToList();
    }

    private static List<string> ReadRecords(MemoryStream file, int field)
    {
        return PackageEditor.Read(file, "pivotCache/pivotCacheRecords1.xml").Descendants(Main + "r").Select(record => record.Elements().ElementAt(field).Attribute("v")!.Value).ToList();
    }

    /// <summary>
    /// Read the fields and the items of the formats.
    /// </summary>
    private static List<string> ReadFormats(MemoryStream file)
    {
        return PackageEditor.Read(file, "xl/pivotTables/pivotTable.xml").Descendants(Main + "format").Descendants(Main + "reference").Where(reference => reference.HasElements)
            .Select(reference => reference.Attribute("field")!.Value + ":" + string.Join(",", reference.Elements().Select(item => item.Attribute("v")!.Value)))
            .Order(StringComparer.Ordinal)
            .ToList();
    }
}
