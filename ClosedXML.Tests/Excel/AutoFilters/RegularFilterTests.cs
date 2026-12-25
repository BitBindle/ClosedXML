using System;
using System.Linq;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.AutoFilters
{
    [TestFixture]
    public class RegularFilterTests
    {
        [Test]
        public void DateTimeGrouping_and_regular_values_can_be_used_together()
        {
            // OpenXML SDK validator considers filter and dateTimeGroup filter elements together to
            // be an error, but it isn't (XSD allows and Excel reads). Therefore, disable
            // validation for the test.
            TestHelper.CreateSaveLoadAssert(
                (_, ws) =>
                {
                    var autoFilter = ws.Cell("A1").InsertData(new object[]
                    {
                        "Data",
                        1, 2,
                        new DateTime(2015, 7, 25),
                        new DateTime(2015, 8, 25),
                    }).SetAutoFilter();
                    autoFilter.Column(1)
                        .AddFilter(1)
                        .AddDateGroupFilter(new DateTime(2015, 8, 1), XLDateTimeGrouping.Month);
                },
                (_, ws) =>
                {
                    ws.AutoFilter.Reapply();
                    var dataVisibility = ws.Rows("2:5").Select(row => !row.IsHidden);
                    CollectionAssert.AreEqual(new[] { true, false, false, true }, dataVisibility);
                }, false);
        }

        [Test]
        public void Many_filter_values_match_each_cell_that_has_the_text_or_the_date([Values] bool copySheet)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").InsertData(new object[]
            {
                "Data",
                "ab", "AC", 5, "x", Blank.Value,
                new DateTime(2015, 7, 25, 10, 20, 30), new DateTime(2015, 8, 25), new DateTime(2016, 8, 25),
                new DateTime(2017, 1, 1, 10, 20, 30), new DateTime(2017, 1, 1, 10, 21, 0), new DateTime(2017, 1, 1, 11, 20, 30),
                new DateTime(2018, 1, 1, 10, 20, 30, 999), new DateTime(2018, 1, 1, 10, 20, 31), new DateTime(2019, 3, 4, 5, 6, 7),
                new DateTime(2020, 3, 4, 5, 0, 0), new DateTime(2020, 3, 4, 6, 0, 0),
            }).SetAutoFilter().Column(1)
                .AddFilter("AB").AddFilter("AB").AddFilter("ac").AddFilter(5)
                .AddDateGroupFilter(new DateTime(2015, 7, 1), XLDateTimeGrouping.Month)
                .AddDateGroupFilter(new DateTime(2016, 1, 1), XLDateTimeGrouping.Year)
                .AddDateGroupFilter(new DateTime(2017, 1, 1, 10, 20, 59), XLDateTimeGrouping.Minute)
                .AddDateGroupFilter(new DateTime(2018, 1, 1, 10, 20, 30), XLDateTimeGrouping.Second)
                .AddDateGroupFilter(new DateTime(2019, 3, 4), XLDateTimeGrouping.Day)
                .AddDateGroupFilter(new DateTime(2020, 3, 4, 5, 6, 7), XLDateTimeGrouping.Hour);
            if (copySheet)
                ws = ws.CopyTo("Copy");

            ws.AutoFilter.Reapply();

            CollectionAssert.AreEqual(new[] { 1, 2, 3, 4, 7, 9, 10, 13, 15, 16 }, ws.AutoFilter.VisibleRows.Select(row => row.RowNumber()));
        }

        [Test]
        public void Clear_removes_the_values_of_the_filter()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            var column = ws.Cell("A1").InsertData(new object[] { "Data", "a", "b", "c", new DateTime(2020, 1, 1) }).SetAutoFilter().Column(1);
            column.AddFilter("a").AddDateGroupFilter(new DateTime(2020, 1, 1), XLDateTimeGrouping.Year);

            column.Clear();
            column.AddFilter("b").AddFilter("c");

            CollectionAssert.AreEqual(new[] { 1, 3, 4 }, ws.AutoFilter.VisibleRows.Select(row => row.RowNumber()));
        }

        [Test]
        [Issue("230")]
        public void Time_of_reapply_does_not_grow_with_the_number_of_filter_values([Values] bool useDates)
        {
            // A comparison of each cell with each value needs seconds.
            const int count = 20000;
            var values = Enumerable.Range(1, count).Select(i => useDates ? (XLCellValue)new DateTime(1950, 1, 1).AddDays(i) : "Value " + i).ToList();
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").Value = "Data";
            for (var i = 0; i < count; ++i)
                ws.Cell(i + 2, 1).Value = values[i];

            var column = ws.Range(1, 1, count + 1, 1).SetAutoFilter().Column(1);
            foreach (var value in values.Skip(1))
            {
                if (useDates)
                    column.AddDateGroupFilter(value.GetDateTime(), XLDateTimeGrouping.Day, reapply: false);
                else
                    column.AddFilter(value, reapply: false);
            }

            var stopwatch = System.Diagnostics.Stopwatch.StartNew();
            ws.AutoFilter.Reapply();
            stopwatch.Stop();

            Assert.Less(stopwatch.ElapsedMilliseconds, 1000);
            Assert.AreEqual(2, ws.AutoFilter.HiddenRows.Single().RowNumber());
        }

        [Test]
        [SetCulture("cs-CZ")]
        public void Regular_number_value_is_compared_as_text_against_formatted_text()
        {
            new AutoFilterTester(f => f.AddFilter(1.5))
                .Add(1.5, true)
                .Add("1.5", false)
                .Add("1,5", true)
                .Add("1,50", false)
                .Add(1.5, nf => nf.SetNumberFormatId((int)XLPredefinedFormat.Number.PercentPrecision2), false)
                .Add(700, nf => nf.SetFormat("\"1,5\""), true)
                .AssertVisibility();
        }

        [Test]
        [SetCulture("cs-CZ")]
        public void Regular_logical_value_is_compared_as_text_against_formatted_text()
        {
            new AutoFilterTester(f => f.AddFilter(false))
                .Add(false, true)
                .Add(0, false)
                .Add("FALSE", true)
                .Add("TRUE", false)
                .Add(true, false)
                .Add(77, nf => nf.SetFormat("\"FALSE\""), true)
                .AssertVisibility();
        }

        [Test]
        [SetCulture("cs-CZ")]
        public void Regular_error_value_is_compared_as_text_against_formatted_text()
        {
            new AutoFilterTester(f => f.AddFilter("#VALUE!"))
                .Add(XLError.IncompatibleValue, true)
                .Add(2, false)
                .Add("#VALUE!", true)
                .AssertVisibility();
        }

        [Test]
        public void Pattern_is_not_interpreted_as_wildcard()
        {
            new AutoFilterTester(f => f.AddFilter("A*"))
                .Add("A*", true)
                .Add("A", false)
                .Add("A something", false)
                .AssertVisibility();
        }
    }
}
