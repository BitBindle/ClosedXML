using System;
using System.Globalization;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

[TestFixture]
public class CalendarOfCultureTests
{
    // The recorded results of Excel in the language Thai are equal to the results in English.
    [TestCase("th-TH", "DATEVALUE(\"2024-03-15\")", 45366)]
    [TestCase("th-TH", "YEAR(\"2024-12-31\")", 2024)]
    [TestCase("th-TH", "\"2024-01-01\"+1", 45293)]
    [TestCase("th-TH", "WEEKDAY(\"2024-03-15\")", 6)]
    [TestCase("th-TH", "DATEDIF(\"2024/1/10\",\"2025/1/10\",\"D\")", 366)]
    [TestCase("th-TH", "DATEVALUE(\"15/3/2024\")", 45366)]
    [TestCase("th-TH", "YEAR(\"15/3/2567\")", 2567)]
    [TestCase("en-US", "DATEVALUE(\"2024-03-15\")", 45366)]
    [TestCase("fa-IR", "DATEVALUE(\"2024-03-15\")", 45366)]
    [TestCase("ar-SA", "DATEVALUE(\"2024-03-15\")", 45366)]
    [Issue("359")]
    public void Text_with_a_date_has_a_year_of_the_gregorian_calendar(string culture, string formula, double expected)
    {
        RunWithCulture(culture, () =>
        {
            using var wb = new XLWorkbook();
            var cell = wb.AddWorksheet().Cell("A1");

            cell.FormulaA1 = formula;

            Assert.AreEqual(expected, cell.Value.GetNumber());
            Assert.AreEqual(expected, XLWorkbook.EvaluateExprCurrent(formula).GetNumber());
        });
    }

    [TestCase("th-TH")]
    [TestCase("fa-IR")]
    [TestCase("ar-SA")]
    [Issue("359")]
    public void Conversions_outside_of_formulas_also_use_the_gregorian_calendar(string culture)
    {
        RunWithCulture(culture, () =>
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").Value = "Date";
            ws.Cell("A2").Value = "2024-03-15";
            ws.Cell("A3").Value = new DateTime(2024, 3, 15);
            ws.Cell("A4").Value = new DateTime(2024, 3, 16);

            Assert.AreEqual(45366, ws.Cell("A2").GetValue<double>());

            ws.Range("A1:A4").SetAutoFilter().Column(1).NotEqualTo("2024-03-15");
            Assert.IsTrue(ws.Row(3).IsHidden);
            Assert.IsFalse(ws.Row(4).IsHidden);
        });
    }

    [TestCase("th-TH")]
    [TestCase("fa-IR")]
    [TestCase("ar-SA")]
    [Issue("469")]
    public void Date_after_an_elapsed_time_has_the_month_of_the_gregorian_calendar(string culture)
    {
        RunWithCulture(culture, () =>
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").Value = 45366;
            ws.Cell("A1").Style.NumberFormat.Format = "d mmmm";
            ws.Cell("A2").Value = 45366;
            ws.Cell("A2").Style.NumberFormat.Format = "[h] d mmmm";

            Assert.AreEqual("1088784 " + ws.Cell("A1").GetFormattedString(), ws.Cell("A2").GetFormattedString());
        });
    }

    // The filter converts the date to a text and reads the text again.
    [TestCase("th-TH")]
    [TestCase("fa-IR")]
    [TestCase("ar-SA")]
    [Issue("359")]
    public void Text_of_a_date_is_the_same_date_again(string culture)
    {
        RunWithCulture(culture, () =>
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").Value = "Date";
            ws.Cell("A2").Value = new DateTime(2024, 3, 15);
            ws.Cell("A3").Value = new DateTime(2024, 3, 16);

            StringAssert.Contains("2024", ws.Cell("A2").GetString());
            ws.Cell("B2").Value = ws.Cell("A2").GetString();
            Assert.AreEqual(45366, ws.Cell("B2").GetValue<double>());

            ws.Range("A1:A3").SetAutoFilter().Column(1).NotEqualTo(new DateTime(2024, 3, 15));
            Assert.AreEqual((true, false), (ws.Row(2).IsHidden, ws.Row(3).IsHidden));
        });
    }

    [Test]
    [Issue("359")]
    public void Change_of_a_culture_object_changes_the_result()
    {
        using var wb = new XLWorkbook();
        var cell = wb.AddWorksheet().Cell("A1");
        cell.Value = 1.5;
        cell.Style.NumberFormat.Format = "0.0";
        var culture = new CultureInfo("th-TH");
        Assert.AreEqual("1.5", cell.GetFormattedString(culture));

        culture.NumberFormat.NumberDecimalSeparator = ",";

        Assert.AreEqual("1,5", cell.GetFormattedString(culture));
    }

    [TestCase("th-TH")]
    [TestCase("fa-IR")]
    [TestCase("ar-SA")]
    [Issue("359")]
    public void Name_of_a_month_is_from_the_gregorian_calendar(string culture)
    {
        RunWithCulture(culture, () =>
        {
            using var wb = new XLWorkbook();
            var cell = wb.AddWorksheet().Cell("A1");
            cell.Value = new DateTime(2024, 3, 15);
            cell.Style.NumberFormat.Format = "mmmm";
            var march = new CultureInfo(culture) { DateTimeFormat = { Calendar = new GregorianCalendar(GregorianCalendarTypes.Localized) } }.DateTimeFormat.MonthNames[2];

            Assert.AreEqual(march, cell.GetFormattedString());
            cell.Value = 45366;
            cell.Style.NumberFormat.Format = "[>50000]0;mmmm";
            Assert.AreEqual(march, cell.GetFormattedString());
            Assert.AreEqual(march, wb.Evaluate("TEXT(45366,\"mmmm\")"));
            Assert.AreEqual(45366, wb.Evaluate($"DATEVALUE(\"15-{march}-2024\")"));
        });
    }

    private static void RunWithCulture(string culture, Action action)
    {
        var originalCulture = CultureInfo.CurrentCulture;
        try
        {
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture);
            action();
        }
        finally
        {
            CultureInfo.CurrentCulture = originalCulture;
        }
    }
}
