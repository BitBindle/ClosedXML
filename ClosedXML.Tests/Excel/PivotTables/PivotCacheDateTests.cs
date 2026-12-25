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
        ("negative duration of days", new TimeSpan(-50, -6, 0, 0), "1899-11-09T18:00:00"),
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

            // The number 60.5 has no date.
            XLCellValue absent = TimeSpan.FromDays(60.5);
            var exception = Assert.Throws<ArgumentException>(() => filter.AddSelectedValue(absent));
            StringAssert.Contains($"'{absent}'", exception!.Message);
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
        RemoveSharedItems(file);
        using var loaded = new XLWorkbook(file);

        GetFilter(loaded).AddSelectedValue(new DateTime(1899, 12, 30, 14, 30, 0));

        using var saved = PackageEditor.Save(loaded, validate: false);
        CollectionAssert.AreEqual(new[] { "1899-12-30T14:30:00" }, ReadSharedItems(saved, 0));
    }

    /// <summary>
    /// The version before the common rule wrote each shared item before 1900-03-01 one day too late. It wrote the records of times
    /// correctly, and the records of dates one day too late. The load can correct only a field that has no early dates.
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
        AssertItems(wb, "mixed", new(1900, 1, 1, 14, 30, 0), new(1900, 1, 6), new(2024, 1, 1));
        using var saved = PackageEditor.Save(wb);
        CollectionAssert.AreEqual(new[] { "1899-12-30T14:30:00", "1899-12-31T14:30:00", "1899-12-30T08:00:00" }, ReadSharedItems(saved, 0));
        Assert.AreEqual(ReadRecords(saved, 0), ReadSharedItems(saved, 0));
        foreach (var field in new[] { 1, 2 })
        {
            Assert.AreEqual(ReadSharedItems(file, field), ReadSharedItems(saved, field));
            Assert.AreEqual(ReadRecords(file, field), ReadRecords(saved, field));
        }

        using var loaded = new XLWorkbook(saved);
        var workbook = isSavedBetween ? loaded : wb;
        workbook.Worksheet("Data").Range("A2:D4").Sort("D DESC");

        GetPivotTable(workbook).PivotCache.Refresh();

        using var refreshed = PackageEditor.Save(workbook);
        CollectionAssert.AreEqual(new[] { "1899-12-30T08:00:00", "1899-12-31T14:30:00", "1899-12-30T14:30:00" }, ReadSharedItems(refreshed, 0));
        CollectionAssert.AreEquivalent(new[] { "1900-01-04T00:00:00", "1900-02-27T00:00:00", "2024-01-01T00:00:00" }, ReadSharedItems(refreshed, 1));
        CollectionAssert.AreEquivalent(new[] { "1899-12-30T14:30:00", "1900-01-04T00:00:00", "2024-01-01T00:00:00" }, ReadSharedItems(refreshed, 2));
        foreach (var field in new[] { 0, 1, 2 })
            Assert.AreEqual(ReadRecords(refreshed, field), ReadSharedItems(refreshed, field));

        CollectionAssert.AreEqual(new[] { "0:1", "1:0" }, ReadFormats(refreshed));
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
        RemoveSharedItems(file);
        using var loaded = new XLWorkbook(file);

        Assert.Throws<ArgumentException>(() => GetFilter(loaded).AddSelectedValue(new DateTime(1900, 1, 1)));

        GetFilter(loaded).AddSelectedValue(new DateTime(1900, 1, 2));
        Assert.AreEqual((XLCellValue)new DateTime(1900, 1, 2), GetFilter(loaded).SelectedValues.Single());
    }

    /// <summary>
    /// The records show that each shared item is one day too late.
    /// </summary>
    [Test]
    [Issue("326")]
    public void File_of_an_old_version_gets_the_times_of_the_records([Values] bool hasContent)
    {
        var random = new Random(1);
        for (var i = 0; i < 20; i++)
        {
            // Equal times have one shared item. A duration from 60 days on does not have an early date in the shared items.
            var minutes = Enumerable.Range(0, random.Next(1, 5)).Select(_ => random.Next(-1440, i % 2 == 0 ? 1440 : 59 * 1440)).ToList();
            var values = minutes.Concat(minutes.Take(random.Next(3))).Select(value => (XLCellValue)TimeSpan.FromMinutes(value)).ToArray();
            random.Shuffle(values);
            using var wb = CreateWorkbook(values);
            using var file = PackageEditor.Save(wb);
            var (sharedItems, records) = (ReadSharedItems(file, 0), ReadRecords(file, 0));
            MoveSharedItemsToNextDay(file, hasContent ? "caption" : null);
            CollectionAssert.AreNotEqual(sharedItems, ReadSharedItems(file, 0));

            using var loaded = new XLWorkbook(file);
            using var saved = PackageEditor.Save(loaded);

            Assert.AreEqual(sharedItems, ReadSharedItems(saved, 0));
            Assert.AreEqual(records, ReadRecords(saved, 0));
            Assert.AreEqual(hasContent, PackageEditor.Read(saved, "pivotCache/pivotCacheDefinition1.xml").Descendants(Main + "sharedItems").First().Elements().All(item => item.Attribute("c") is not null));
            CollectionAssert.AreEqual(GetSharedItems(wb, "a"), GetSharedItems(loaded, "a"));
        }
    }

    /// <summary>
    /// The records of a field with times and early dates do not show which shared items are late, so the load keeps all of them.
    /// </summary>
    [Test]
    [Issue("326")]
    public void File_with_late_dates_and_late_times_does_not_change([Values] bool isReversed)
    {
        var values = new XLCellValue[] { new TimeSpan(14, 30, 0), new DateTime(1900, 1, 5), new DateTime(2024, 1, 1) };
        using var wb = CreateWorkbook(isReversed ? values.Reverse().ToArray() : values);
        using var file = PackageEditor.Save(wb);
        PackageEditor.Edit(file, "pivotCache/pivotCacheDefinition1.xml", xml => xml.Replace("<x:d v=\"1899-12-30T14:30:00\"", "<x:d v=\"1899-12-31T14:30:00\"").Replace("1900-01-04", "1900-01-05"));
        PackageEditor.Edit(file, "pivotCache/pivotCacheRecords1.xml", xml => xml.Replace("1900-01-04", "1900-01-05"));

        AssertNoChange(file);
    }

    /// <summary>
    /// The shared items of this version are in the records, so the load must not correct them. A field can have a shared item for only
    /// some of the records.
    /// </summary>
    [Test]
    [Issue("326")]
    public void Load_does_not_change_early_dates_of_this_version([Values] bool hasAllSharedItems)
    {
        var random = new Random(2);
        for (var i = 0; i < 40; i++)
        {
            // Many values have the same time on the next day.
            var values = Enumerable.Range(0, random.Next(1, 7)).Select(_ => GetValue(random.Next(4) == 0 ? random.Next(-3, 70) : random.Next(4), random.Next(2) * 0.25)).ToArray();
            using var wb = CreateWorkbook(values);
            using var file = PackageEditor.Save(wb);
            if (hasAllSharedItems)
            {
                AssertNoChange(file);
                continue;
            }

            RemoveSharedItems(file);
            using var loaded = new XLWorkbook(file);
            var selected = values.Take(random.Next(1, values.Length + 1)).ToList();
            GetFilter(loaded).AddSelectedValues(selected);
            using var saved = PackageEditor.Save(loaded);
            Assert.AreEqual(ReadRecords(file, 0), ReadRecords(saved, 0));

            AssertNoChange(saved);

            using var loadedAgain = new XLWorkbook(saved);
            var expected = selected.Select(value => XLPivotCacheValue.ToPivotDate(value)).Distinct();
            CollectionAssert.AreEquivalent(expected, GetFilter(loadedAgain).SelectedValues.Select(value => XLPivotCacheValue.ToPivotDate(value)));
        }

        XLCellValue GetValue(int day, double time)
        {
            var isDate = day > 0 && random.Next(2) == 0;
            return isDate ? new DateTime(1899, 12, 31).AddDays(day + time) : TimeSpan.FromDays(day + time);
        }
    }

    [Test]
    [Issue("326")]
    public void Filter_keeps_a_duration_of_a_record_without_a_shared_item()
    {
        using var wb = CreateWorkbook(TimeSpan.FromDays(1), TimeSpan.FromDays(2));
        using var file = PackageEditor.Save(wb);
        RemoveSharedItems(file);
        using var loaded = new XLWorkbook(file);
        GetFilter(loaded).AddSelectedValue(TimeSpan.FromDays(2));
        using var saved = PackageEditor.Save(loaded);

        using var loadedAgain = new XLWorkbook(saved);
        using var savedAgain = PackageEditor.Save(loadedAgain);

        Assert.AreEqual(2, GetFilter(loadedAgain).SelectedValues.Single().GetUnifiedNumber());
        CollectionAssert.AreEqual(new[] { "1900-01-01T00:00:00" }, ReadSharedItems(savedAgain, 0));
        CollectionAssert.AreEqual(new[] { "1899-12-31T00:00:00", "1900-01-01T00:00:00" }, ReadRecords(savedAgain, 0));
    }

    /// <summary>
    /// The value of the next day is a different value.
    /// </summary>
    [Test]
    [Issue("326")]
    public void Filter_throws_for_a_time_that_the_field_does_not_have([Values] bool isLoaded)
    {
        using var wb = CreateWorkbook(new TimeSpan(38, 30, 0), new TimeSpan(8, 0, 0));
        using var file = PackageEditor.Save(wb);
        using var loaded = new XLWorkbook(file);
        var filter = GetFilter(isLoaded ? loaded : wb);

        foreach (var value in new XLCellValue[] { new TimeSpan(14, 30, 0), new DateTime(1899, 12, 31, 14, 30, 0), new DateTime(1899, 12, 30, 14, 30, 0) })
            Assert.Throws<ArgumentException>(() => filter.AddSelectedValue(value));

        filter.AddSelectedValue(new TimeSpan(38, 30, 0));
        Assert.AreEqual((XLCellValue)new DateTime(1900, 1, 1, 14, 30, 0), filter.SelectedValues.Single());
    }

    /// <summary>
    /// The file has a date one day too late, and no record shows this. Only a refresh corrects the date.
    /// </summary>
    [Test]
    [Issue("326")]
    public void Early_date_of_an_old_version_stays_late_until_a_refresh([Values] bool isRefreshed)
    {
        using var file = OpenOldFile();
        using var wb = new XLWorkbook(file);
        if (isRefreshed)
            GetPivotTable(wb).PivotCache.Refresh();

        GetPivotTable(wb).ColumnLabels.Clear();
        var filter = GetPivotTable(wb).ReportFilters.Add("date");
        var (value, otherValue) = isRefreshed ? (new DateTime(1900, 1, 5), new DateTime(1900, 1, 6)) : (new DateTime(1900, 1, 6), new DateTime(1900, 1, 5));

        Assert.Throws<ArgumentException>(() => filter.AddSelectedValue(otherValue));
        filter.AddSelectedValue(value);

        Assert.AreEqual((XLCellValue)value, filter.SelectedValues.Single());
    }

    /// <summary>
    /// Excel has no dates before 1900. The pivot cache has a negative duration as a date before 1899-12-30, and a file of a different
    /// program can also have such a date.
    /// </summary>
    [Test]
    [Issue("326")]
    public void Filter_accepts_the_date_of_the_file([Values] bool isLoaded)
    {
        using var wb = CreateWorkbook(TimeSpan.FromHours(-6), TimeSpan.FromHours(-30), new TimeSpan(14, 30, 0));
        using var file = PackageEditor.Save(wb);
        using var loaded = new XLWorkbook(file);
        var filter = GetFilter(isLoaded ? loaded : wb);

        filter.AddSelectedValue(new DateTime(1899, 12, 29, 18, 0, 0));

        Assert.AreEqual(new DateTime(1899, 12, 29, 18, 0, 0), filter.SelectedValues.Single().GetDateTime());
        Assert.Throws<ArgumentException>(() => filter.AddSelectedValue(new DateTime(1899, 12, 30, 18, 0, 0)));
    }

    /// <summary>
    /// The number of an early <see cref="DateTime"/> has a negative day and a positive time of day.
    /// </summary>
    [Test]
    [Issue("326")]
    public void Filter_selects_a_date_before_1899_and_not_the_day_before([Values] bool isLoaded)
    {
        var dates = new[] { new DateTime(1850, 5, 4), new DateTime(1850, 5, 5), new DateTime(1850, 5, 5, 6, 0, 0), new DateTime(1850, 5, 7, 18, 0, 0) };
        var cellDates = isLoaded ? Enumerable.Range(1, dates.Length).Select(day => new DateTime(2024, 1, day)).ToArray() : dates;
        foreach (var date in dates)
        {
            using var wb = CreateWorkbook(cellDates.Select(value => (XLCellValue)value).ToArray());
            using var file = PackageEditor.Save(wb);
            foreach (var part in new[] { "pivotCache/pivotCacheDefinition1.xml", "pivotCache/pivotCacheRecords1.xml" })
                PackageEditor.Edit(file, part, xml => dates.Zip(cellDates).Aggregate(xml, (text, pair) => text.Replace(pair.Second.ToString("s"), pair.First.ToString("s"))));

            CollectionAssert.AreEqual(dates.Select(value => value.ToString("s")), ReadRecords(file, 0));
            using var loaded = new XLWorkbook(file);
            var filter = GetFilter(isLoaded ? loaded : wb);

            filter.AddSelectedValue(date);

            Assert.AreEqual(date, filter.SelectedValues.Single().GetDateTime());
        }
    }

    /// <summary>
    /// Each date of a file has a different value in the API, and the API finds the date again by this value.
    /// </summary>
    [Test]
    [Issue("326")]
    public void Each_date_of_the_file_has_its_own_value()
    {
        var times = new[] { TimeSpan.Zero, new TimeSpan(0, 0, 0, 0, 1), new TimeSpan(6, 0, 0), new TimeSpan(14, 30, 0), new TimeSpan(0, 23, 59, 59, 999) };
        var firstDays = new[] { new DateTime(1, 1, 1), new DateTime(1, 1, 2), new DateTime(99, 12, 31), new DateTime(100, 1, 1), new DateTime(100, 1, 2) };
        var days = Enumerable.Range(0, (new DateTime(1900, 3, 6) - new DateTime(1800, 1, 1)).Days).Select(day => new DateTime(1800, 1, 1).AddDays(day));
        var dates = firstDays.Concat(days).SelectMany(day => times.Select(time => day + time)).ToList();
        var items = new XLPivotCacheSharedItems();
        dates.ForEach(items.AddDateTime);

        var values = items.GetCellValues().ToList();

        CollectionAssert.AllItemsAreUnique(values.Select(value => value.GetUnifiedNumber()));
        for (var i = 0; i < dates.Count; i++)
        {
            var date = dates[i];
            Assert.AreEqual(date, XLPivotCacheValue.ToPivotDate(values[i]));
            if (date.Year < 100)
                continue;

            // The value of the file has the same meaning. A time and an early date of a cell are one day later.
            var isCellDate = date >= new DateTime(1899, 12, 30) && date < new DateTime(1900, 3, 1);
            if (!isCellDate)
                Assert.AreEqual((XLCellValue)date, values[i]);
            else if (date < new DateTime(1900, 2, 28))
                Assert.AreEqual((XLCellValue)date.AddDays(1), values[i]);

            if (date < new DateTime(1899, 12, 31) || !isCellDate)
                Assert.AreEqual(date, XLPivotCacheValue.ToPivotDate(date));

            Assert.AreEqual(date, XLPivotCacheValue.ToPivotDate(date - new DateTime(1899, 12, 30)));
        }
    }

    /// <summary>
    /// The filter gets the same values after a save and a load.
    /// </summary>
    [Test]
    [Issue("326")]
    public void Selected_values_select_the_same_dates_again()
    {
        var random = new Random(3);
        for (var i = 0; i < 25; i++)
        {
            var values = Enumerable.Range(0, 8).Select(_ => GetValue()).ToArray();
            using var wb = CreateWorkbook(values);
            using var file = PackageEditor.Save(wb);
            CollectionAssert.AreEqual(values.Select(value => GetPivotDate(value).ToString("s")), ReadRecords(file, 0));
            AssertNoChange(file);
            using var loaded = new XLWorkbook(file);
            GetFilter(loaded).AddSelectedValues(values.Take(3));
            var selected = GetFilter(loaded).SelectedValues;
            GetPivotTable(loaded).ReportFilters.Remove("a");
            GetPivotTable(loaded).ReportFilters.Add("a").AddSelectedValues(selected);
            using var saved = PackageEditor.Save(loaded);
            using var loadedAgain = new XLWorkbook(saved);

            CollectionAssert.AreEquivalent(selected, GetFilter(loadedAgain).SelectedValues);
            CollectionAssert.AreEquivalent(values.Take(3).Select(GetPivotDate).Distinct(), selected.Select(XLPivotCacheValue.ToPivotDate));
            Assert.AreEqual(ReadSharedItems(file, 0), ReadSharedItems(saved, 0));
            Assert.AreEqual(ReadRecords(file, 0), ReadRecords(saved, 0));
        }

        XLCellValue GetValue()
        {
            // Many values have the same time on a different day.
            var time = TimeSpan.FromHours(random.Next(4) * 6);
            return random.Next(4) switch
            {
                0 => new DateTime(1800, 1, 1).AddDays(random.Next(36588)) + time,
                1 => new DateTime(1899, 12, 27).AddDays(random.Next(8)) + time,
                2 => new DateTime(1900, 2, 26).AddDays(random.Next(8)) + time,
                _ => TimeSpan.FromDays(random.Next(-4, 64)) + time
            };
        }

        static DateTime GetPivotDate(XLCellValue value)
        {
            if (value.IsTimeSpan)
                return new DateTime(1899, 12, 30) + value.GetTimeSpan();

            var date = value.GetDateTime();
            return date >= new DateTime(1899, 12, 31) && date < new DateTime(1900, 3, 1) ? date.AddDays(-1) : date;
        }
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

    /// <summary>
    /// Make a file as Excel does for a field without an axis. The records have the values, and the field has no shared items.
    /// </summary>
    private static void RemoveSharedItems(MemoryStream file)
    {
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
    }

    /// <summary>
    /// Make a file as the version with the late shared items did. It wrote the records of times correctly.
    /// </summary>
    private static void MoveSharedItemsToNextDay(MemoryStream file, string content = null)
    {
        PackageEditor.Edit(file, "pivotCache/pivotCacheDefinition1.xml", xml =>
        {
            var definition = XElement.Parse(xml);
            foreach (var item in definition.Descendants(Main + "sharedItems").First().Elements())
            {
                item.SetAttributeValue("v", ((DateTime)item.Attribute("v")).AddDays(1).ToString("s"));
                item.SetAttributeValue("c", content);
            }

            return definition.ToString();
        });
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

    /// <summary>
    /// Check that a load and a save, two times, keep the dates of the field <c>a</c>.
    /// </summary>
    private static void AssertNoChange(MemoryStream file)
    {
        var (sharedItems, records) = (ReadSharedItems(file, 0), ReadRecords(file, 0));
        using var wb = new XLWorkbook(file);
        using var saved = PackageEditor.Save(wb);
        using var loaded = new XLWorkbook(saved);
        using var savedAgain = PackageEditor.Save(loaded);
        foreach (var newFile in new[] { saved, savedAgain })
        {
            Assert.AreEqual(sharedItems, ReadSharedItems(newFile, 0));
            Assert.AreEqual(records, ReadRecords(newFile, 0));
        }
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
