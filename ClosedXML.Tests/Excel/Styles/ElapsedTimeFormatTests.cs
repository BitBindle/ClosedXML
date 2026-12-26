using System;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Xml.Linq;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.Styles;

/// <summary>
/// A cell with a format for an elapsed time, for example <c>[h]:mm</c>, has a duration and not a date.
/// </summary>
[TestFixture]
[Issue("343")]
internal class ElapsedTimeFormatTests
{
    private const string SheetPath = "xl/worksheets/sheet1.xml";

    [Test]
    public void Number_with_elapsed_time_is_loaded_as_time_span_and_keeps_its_number(
        [Values("[h]:mm", "[hh]:mm", "[HH]:MM", "[m]", "[mm]:ss", "[s]", "[ss].00", "[Red][h]:mm", "[>1][h]:mm;[h]:mm", "[h]:mm:ss")] string format,
        [Values(0.75, 1.25, 1500.5, -0.5)] double number,
        [Values] bool use1904DateSystem)
    {
        using var file = CreateFile(format, use1904DateSystem, number);
        using var wb = new XLWorkbook(file);
        var value = wb.Worksheet(1).Cell("A1").Value;
        Assert.AreEqual(XLDataType.TimeSpan, value.Type);
        Assert.AreEqual(TimeSpan.FromDays(number), value.GetTimeSpan());

        using var saved = PackageEditor.Save(wb);

        Assert.AreEqual(new[] { FormattableString.Invariant($"<v>{number}</v>") }, PackageEditor.ReadElements(saved, SheetPath, "v"));
    }

    [TestCase(false, 45000.75)]
    [TestCase(true, 46462.75)]
    public void Number_with_date_and_elapsed_time_is_loaded_as_date(bool use1904DateSystem, double expected)
    {
        using var file = CreateFile("dd [h]:mm", use1904DateSystem, 45000.75);
        using var wb = new XLWorkbook(file);
        var value = wb.Worksheet(1).Cell("A1").Value;
        Assert.AreEqual(XLDataType.DateTime, value.Type);
        Assert.AreEqual(expected, value.GetUnifiedNumber());

        using var saved = PackageEditor.Save(wb);
        Assert.AreEqual(new[] { "<v>45000.75</v>" }, PackageEditor.ReadElements(saved, SheetPath, "v"));
    }

    [TestCase("[h]:mm", 1.25, "30:00")]
    [TestCase("[mm]:ss", 0.75, "1080:00")]
    [TestCase("[s]", 0.75, "64800")]
    [TestCase("[Red][h]:mm", 0.75, "18:00")]
    public void Formatted_string_is_the_elapsed_time_in_each_date_system(string format, double number, string expected)
    {
        foreach (var use1904DateSystem in new[] { false, true })
        {
            using var file = CreateFile(format, use1904DateSystem, number);
            using var wb = new XLWorkbook(file);
            Assert.AreEqual(expected, wb.Worksheet(1).Cell("A1").GetFormattedString(CultureInfo.InvariantCulture));
        }
    }

    [Test]
    public void Formula_result_with_elapsed_time_keeps_its_number([Values] bool use1904DateSystem)
    {
        using var wb = new XLWorkbook { Use1904DateSystem = use1904DateSystem };
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = 1500;
        ws.Cell("A2").FormulaA1 = "A1+0.5";
        ws.Cell("A2").Style.NumberFormat.SetFormat("[h]:mm");

        using var first = SaveResults(wb);
        CollectionAssert.Contains(PackageEditor.ReadElements(first, SheetPath, "v"), "<v>1500.5</v>");
        using var loaded = new XLWorkbook(first);
        var cell = loaded.Worksheet(1).Cell("A2");
        Assert.AreEqual(TimeSpan.FromDays(1500.5), cell.CachedValue);
        Assert.AreEqual(1501.5, loaded.Worksheet(1).Evaluate("A2+1"));

        using var second = SaveResults(loaded);
        CollectionAssert.Contains(PackageEditor.ReadElements(second, SheetPath, "v"), "<v>1500.5</v>");

        loaded.RecalculateAllFormulas();
        Assert.AreEqual(1500.5, cell.CachedValue.GetUnifiedNumber());
        using var third = SaveResults(loaded);
        CollectionAssert.Contains(PackageEditor.ReadElements(third, SheetPath, "v"), "<v>1500.5</v>");

        static MemoryStream SaveResults(XLWorkbook workbook)
        {
            var stream = new MemoryStream();
            workbook.SaveAs(stream, new ClosedXML.Excel.SaveOptions { EvaluateFormulasBeforeSaving = true });
            return stream;
        }
    }

    [TestCase("[h]", 0.142857142857143)]
    [TestCase("h:mm", 0.142857142857143)]
    [TestCase("[s]", 20_000_000)]
    [TestCase("[s]", -20_000_000)]
    public void Formula_uses_the_exact_number_of_an_elapsed_time(string format, double number)
    {
        using var file = CreateFile(format, use1904DateSystem: false, number);
        using var wb = new XLWorkbook(file);
        var ws = wb.Worksheet(1);
        Assert.AreEqual(XLDataType.TimeSpan, ws.Cell("A1").DataType);
        Assert.AreEqual(number + 1, ws.Evaluate("A1+1"));
        Assert.AreEqual(true, ws.Evaluate(FormattableString.Invariant($"A1={number}")));
    }

    [Test]
    public void Format_does_not_change_the_value_of_a_cell()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = 0.75;
        ws.Cell("A2").Value = new DateTime(2024, 2, 29);
        ws.Cell("A3").Value = TimeSpan.FromHours(30);
        ws.Cells("A1:A3").Style.NumberFormat.SetFormat("[h]:mm");

        Assert.AreEqual(XLDataType.Number, ws.Cell("A1").DataType);
        Assert.AreEqual(XLDataType.DateTime, ws.Cell("A2").DataType);
        Assert.AreEqual("30:00", ws.Cell("A3").GetFormattedString(CultureInfo.InvariantCulture));

        // A new value keeps the format, because the format is not General.
        ws.Cell("A1").Value = TimeSpan.FromHours(6);
        Assert.AreEqual("[h]:mm", ws.Cell("A1").Style.NumberFormat.Format);
    }

    [Test]
    public void Loaded_table_has_a_time_span_column()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertTable(new[] { new { Time = TimeSpan.FromHours(6) }, new { Time = TimeSpan.FromHours(30) } });
        Assert.AreEqual("[h]:mm:ss", ws.Cell("A2").Style.NumberFormat.Format);
        ws.Cells("A2:A3").Style.NumberFormat.SetFormat("[h]:mm");

        using var saved = PackageEditor.Save(wb);
        using var loaded = new XLWorkbook(saved);
        var dataTable = loaded.Worksheet(1).Tables.Single().AsNativeDataTable();

        Assert.AreEqual(typeof(TimeSpan), dataTable.Columns[0].DataType);
        Assert.AreEqual(new object[] { TimeSpan.FromHours(6), TimeSpan.FromHours(30) }, dataTable.Rows.Cast<System.Data.DataRow>().Select(row => row[0]));
    }

    [Test]
    public void Conditional_format_compares_the_number_of_the_cell()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = TimeSpan.FromHours(30);
        ws.Cell("A1").Style.NumberFormat.SetFormat("[h]:mm");
        ws.Cell("A1").AddConditionalFormat().WhenGreaterThan(1).NumberFormat.SetFormat("[h]:mm");

        using var saved = PackageEditor.Save(wb);
        using var loaded = new XLWorkbook(saved);

        Assert.AreEqual(TimeSpan.FromHours(30), loaded.Worksheet(1).Cell("A1").Value);
        Assert.AreEqual("[h]:mm", loaded.Worksheet(1).ConditionalFormats.Single().Style.NumberFormat.Format);
        Assert.AreEqual(true, loaded.Worksheet(1).Evaluate("A1>1"));
    }

    [Test]
    public void Pivot_cache_has_the_same_date_for_the_item_and_the_record()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = "Time";
        ws.Cell("A2").Value = 0.75;
        ws.Cell("A3").Value = 1.25;
        ws.Cells("A2:A3").Style.NumberFormat.SetFormat("[h]:mm");
        using var source = PackageEditor.Save(wb);
        using var loaded = new XLWorkbook(source);
        var pivotTable = loaded.AddWorksheet().PivotTables.Add("pivot", loaded.Worksheet(1).Cell("A1"), loaded.Worksheet(1).Range("A1:A3"));
        pivotTable.RowLabels.Add("Time");

        using var saved = PackageEditor.Save(loaded);

        var items = GetDates("pivotCacheDefinition");
        Assert.AreEqual(new[] { "1899-12-30T18:00:00", "1899-12-31T06:00:00" }, items);
        Assert.AreEqual(items, GetDates("pivotCacheRecords"));

        string[] GetDates(string partName)
        {
            using var archive = new ZipArchive(saved, ZipArchiveMode.Read, leaveOpen: true);
            using var part = archive.Entries.Single(entry => entry.Name.StartsWith(partName) && entry.Name.EndsWith(".xml")).Open();
            return XElement.Load(part).Descendants(XName.Get("d", PackageEditor.Main)).Select(element => element.Attribute("v")!.Value).ToArray();
        }
    }

    /// <summary>
    /// A pivot cache has a time as a date after 1899-12-30, and the last date is in the year 9999.
    /// </summary>
    [Test]
    public void Pivot_cache_has_a_number_for_a_time_that_is_too_long_for_a_date([Values(3_000_000, -3_000_000)] double number)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new object[] { ("Time", "Sold"), (0.75, 1), (number, 2) });
        ws.Cells("A2:A3").Style.NumberFormat.SetFormat("[h]");
        using var source = PackageEditor.Save(wb);
        using var loaded = new XLWorkbook(source);
        ws = loaded.Worksheet(1);
        var pivotTable = loaded.AddWorksheet().PivotTables.Add("pivot", ws.Cell("A1"), ws.Range("A1:B3"));
        var filter = pivotTable.ReportFilters.Add("Time");
        filter.AddSelectedValue(ws.Cell("A3").Value);

        using var saved = PackageEditor.Save(loaded);
        using var reloaded = new XLWorkbook(saved);
        var selectedValue = reloaded.Worksheet(2).PivotTable("pivot").ReportFilters.Single().SelectedValues.Single();
        Assert.AreEqual((XLCellValue)number, selectedValue);
    }

    [Test]
    public void Pivot_table_accepts_the_value_of_a_loaded_cell([Values("[h]:mm", "[h]", "h:mm")] string format)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new object[] { ("Time", "Sold"), (0.75, 1), (1.25, 2), (-0.5, 3) });
        ws.Cells("A2:A4").Style.NumberFormat.SetFormat(format);
        using var source = PackageEditor.Save(wb);
        using var loaded = new XLWorkbook(source);
        ws = loaded.Worksheet(1);
        var pivotTable = loaded.AddWorksheet().PivotTables.Add("pivot", ws.Cell("A1"), ws.Range("A1:B4"));
        var filter = pivotTable.ReportFilters.Add("Time");
        var baseItem = pivotTable.Values.Add("Sold").ShowAsDifferenceFrom("Time").And(ws.Cell("A4").Value);

        filter.AddSelectedValue(ws.Cell("A2").Value);
        filter.AddSelectedValue(ws.Cell("A3").Value);

        Assert.AreEqual(new[] { 0.75, 1.25 }, filter.SelectedValues.Select(value => value.GetUnifiedNumber()));

        // A pivot cache has a negative time as a date before 1899-12-30.
        Assert.AreEqual(new DateTime(1899, 12, 29, 12, 0, 0), baseItem.BaseItemValue.GetDateTime());
        Assert.Throws<ArgumentException>(() => filter.AddSelectedValue(TimeSpan.FromHours(1)));

        using var saved = PackageEditor.Save(loaded);
        using var reloaded = new XLWorkbook(saved);
        Assert.AreEqual(filter.SelectedValues, reloaded.Worksheet(2).PivotTable("pivot").ReportFilters.Single().SelectedValues);
    }

    /// <summary>
    /// An earlier load gave a cell with this format a number, so the pivot cache of a file can have the number.
    /// </summary>
    [Test]
    public void Pivot_cache_with_the_number_accepts_the_time_of_a_loaded_cell()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new object[] { ("Time", "Sold"), (0.75, 1), (1.25, 2) });
        ws.Cells("A2:A3").Style.NumberFormat.SetFormat("[h]");
        wb.AddWorksheet().PivotTables.Add("pivot", ws.Cell("A1"), ws.Range("A1:B3")).ReportFilters.Add("Time");
        using var source = PackageEditor.Save(wb);
        using var loaded = new XLWorkbook(source);
        var filter = loaded.Worksheet(2).PivotTable("pivot").ReportFilters.Single();

        filter.AddSelectedValue(loaded.Worksheet(1).Cell("A2").Value);

        Assert.AreEqual((XLCellValue)0.75, filter.SelectedValues.Single());
        Assert.Throws<ArgumentException>(() => filter.AddSelectedValue(TimeSpan.FromHours(1)));
    }

    [Test]
    public void Date_group_filter_does_not_find_an_elapsed_time()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = "Time";
        ws.Cell("A2").Value = 1.25;
        ws.Cell("A3").Value = 1.25;
        ws.Cell("A2").Style.NumberFormat.SetFormat("[h]:mm");
        ws.Cell("A3").Style.NumberFormat.SetFormat("yyyy-mm-dd");

        ws.Range("A1:A3").SetAutoFilter().Column(1).AddDateGroupFilter(new DateTime(1900, 1, 1), XLDateTimeGrouping.Day);

        Assert.True(ws.Row(2).IsHidden);
        Assert.False(ws.Row(3).IsHidden);
    }

    private static MemoryStream CreateFile(string format, bool use1904DateSystem, double number)
    {
        using var wb = new XLWorkbook { Use1904DateSystem = use1904DateSystem };
        var cell = wb.AddWorksheet().Cell("A1");
        cell.Value = 0;
        cell.Style.NumberFormat.Format = format;
        var file = PackageEditor.Save(wb);
        return PackageEditor.Edit(file, SheetPath, xml => xml.Replace("<x:v>0<", FormattableString.Invariant($"<x:v>{number}<")));
    }
}
