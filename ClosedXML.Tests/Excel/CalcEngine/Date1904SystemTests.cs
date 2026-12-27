using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using ClosedXML.Excel;
using ClosedXML.Tests.Utils;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

/// <summary>
/// The serial date 0 of the 1904 date system is 1904-01-01. The calculation uses this date system, but a cell with a
/// <see cref="DateTime"/> keeps its day.
/// </summary>
[TestFixture]
[SetCulture("en-US")]
public class Date1904SystemTests
{
    private const string SheetPath = "xl/worksheets/sheet1.xml";

    private static readonly DateTime Date = new(2020, 1, 1);

    [TestCase("DATE(1904,1,1)", 0)]
    [TestCase("DATE(2020,1,1)", 42369)]
    [TestCase("DATE(4,1,2)", 1)]
    [TestCase("DATE(9999,12,31)", 2957003)]
    [TestCase("DATEVALUE(\"2020-01-01\")", 42369)]
    [TestCase("DATEVALUE(\"January 2020\")", 42369)]
    [TestCase("DATEVALUE(\"2020-01-01 24:00:00\")", 42370)]
    [TestCase("VALUE(\"6 PM 2020-01-01\")", 42369.75)]
    [TestCase("VALUE(\"9999-12-31 23:00\")", 2957003.9583333335)]
    [TestCase("VALUE(\"2020-01-01\")", 42369)]
    [TestCase("\"2020-01-01\"+0", 42369)]
    [TestCase("\"1904-01-02 12:00\"+0", 1.5)]
    [TestCase("\"12:00\"+0", 0.5)]
    [TestCase("TIMEVALUE(\"2020-01-01 6:00\")", 0.25)]
    [TestCase("YEAR(0)", 1904)]
    [TestCase("MONTH(0)", 1)]
    [TestCase("DAY(0)", 1)]
    [TestCase("DAY(59)", 29)]
    [TestCase("YEAR(\"2020-01-01\")", 2020)]
    [TestCase("HOUR(2957003.75)", 18)]
    [TestCase("MINUTE(1.02)", 28)]
    [TestCase("SECOND(1.0001)", 9)]
    [TestCase("WEEKDAY(0)", 6)]
    [TestCase("WEEKNUM(DATE(2020,1,5))", 2)]
    [TestCase("ISOWEEKNUM(DATE(2021,1,3))", 53)]
    [TestCase("EDATE(DATE(2020,1,31),1)", 42428)]
    [TestCase("EDATE(DATE(1904,1,1),-1)", -31)]
    [TestCase("EOMONTH(DATE(2020,1,1),1)", 42428)]
    [TestCase("DAYS(\"2020-01-31\",DATE(2020,1,1))", 30)]
    [TestCase("DAYS360(DATE(2020,1,1),\"2020-03-01\")", 60)]
    [TestCase("DATEDIF(DATE(2019,2,3),DATE(2020,1,1),\"MD\")", 29)]
    [TestCase("DATEDIF(DATE(2019,2,3),DATE(2020,1,1),\"YD\")", 332)]
    [TestCase("YEARFRAC(DATE(2020,1,1),DATE(2021,1,1),1)", 1)]
    [TestCase("WORKDAY(DATE(2020,1,1),2,DATE(2020,1,2))", 42374)]
    [TestCase("WORKDAY(DATE(2020,1,1),0)", 42369)]
    [TestCase("WORKDAY.INTL(DATE(2020,1,1),3,11)", 42372)]
    [TestCase("NETWORKDAYS(DATE(2020,1,1),DATE(2020,1,31),DATE(2020,1,2))", 22)]
    [TestCase("NETWORKDAYS.INTL(DATE(2020,1,1),DATE(2020,1,31),11)", 27)]
    [TestCase("COUPNCD(DATE(2020,1,1),DATE(2025,3,1),2)", 42429)]
    [TestCase("COUPPCD(DATE(2020,1,1),DATE(2025,3,1),2)", 42247)]
    [TestCase("COUPDAYS(DATE(2020,1,1),DATE(2025,3,1),2,1)", 182)]
    [Issue("333")]
    public void Function_uses_serial_dates_from_1904(string formula, double expected)
    {
        using var wb = CreateWorkbook();

        Assert.AreEqual(expected, wb.Evaluate(formula).GetNumber(), 1e-10);
    }

    [TestCase("DATE(1903,12,31)", XLError.NumberInvalid)]
    [TestCase("DATE(9999,12,32)", XLError.NumberInvalid)]
    [TestCase("YEAR(-1)", XLError.NumberInvalid)]
    [TestCase("HOUR(2957004.5)", XLError.NumberInvalid)]
    [TestCase("WEEKDAY(2957004)", XLError.NumberInvalid)]
    [TestCase("EDATE(DATE(9999,12,1),1)", XLError.NumberInvalid)]
    [TestCase("EDATE(-1463,0)", XLError.NumberInvalid)]
    [TestCase("WORKDAY(DATE(9999,12,31),1)", XLError.NumberInvalid)]
    [TestCase("WORKDAY(DATE(1904,1,1),-1100)", XLError.NumberInvalid)]
    [TestCase("WORKDAY(-1,1)", XLError.NumberInvalid)]
    [TestCase("DATEVALUE(\"1903-12-31\")", XLError.IncompatibleValue)]
    [TestCase("DATEVALUE(\"December 1903\")", XLError.IncompatibleValue)]
    [TestCase("EDATE(\"1903-12-31\",0)", XLError.IncompatibleValue)]
    [TestCase("\"1903-12-31\"+0", XLError.IncompatibleValue)]
    [TestCase("VALUE(\"9999-12-31 24:00:00\")", XLError.IncompatibleValue)]
    [TestCase("TEXT(2957004,\"yyyy\")", XLError.IncompatibleValue)]
    [TestCase("TEXT(-2957004,\"yyyy\")", XLError.IncompatibleValue)]
    [Issue("333")]
    public void Date_outside_of_the_1904_date_system_is_an_error(string formula, XLError expected)
    {
        using var wb = CreateWorkbook();

        Assert.AreEqual(expected, wb.Evaluate(formula).GetError());
    }

    // Excel does not move the serial date of a text to the 1904 date system in these functions. So the functions use the
    // date that is 1462 days before the date of the text.
    [TestCase("EDATE(\"2020-01-31\",0)", 40937)]
    [TestCase("EDATE(\"2020-01-31\",1)", 40967)]
    [TestCase("EDATE(\"1904-01-01\",0)", -1462)]
    [TestCase("EDATE(\"1908-01-01\",0)", -1)]
    [TestCase("EOMONTH(\"1904-01-01\",0)", -1431)]
    [TestCase("EOMONTH(\"2020-03-15\",0)", 40998)]
    [TestCase("YEARFRAC(\"2020-01-01\",\"2020-12-31\",3)", 1)]
    [TestCase("YEARFRAC(\"2020-01-01\",DATE(2020,12,31),3)", (365 + 1462) / 365d)]
    [TestCase("YEARFRAC(DATE(2020,1,1),\"2020-12-31\",3)", (1462 - 365) / 365d)]
    [Issue("333")]
    public void Text_date_of_some_functions_is_1462_days_earlier(string formula, double expected)
    {
        using var wb = CreateWorkbook();

        Assert.AreEqual(expected, wb.Evaluate(formula).GetNumber(), 1e-10);
    }

    // These functions convert the serial date of the 1900 date system as EDATE does, so the result can be before 1904.
    [TestCase("EOMONTH(DATE(1904,1,1),-1)", -1)]
    [TestCase("COUPPCD(DATE(1904,1,1),DATE(1904,6,15),1)", -200)]
    [Issue("333")]
    public void Result_before_1904_is_a_negative_serial_date(string formula, double expected)
    {
        using var wb = CreateWorkbook();

        Assert.AreEqual(expected, wb.Evaluate(formula).GetNumber());
    }

    [TestCase("WORKDAY(DATE(1904,1,1),-1)")]
    [TestCase("WORKDAY(DATE(1904,1,4),-2)")] // Only the days of the weekend move the result before 1904
    [TestCase("WORKDAY.INTL(DATE(1904,1,1),-1,\"1111000\")")]
    [TestCase("WORKDAY.INTL(1,-2,\"abc\")")]
    [Issue("336")]
    public void Workday_before_1904_is_an_error(string formula)
    {
        using var wb = CreateWorkbook();

        Assert.AreEqual(XLError.NumberInvalid, wb.Evaluate(formula).GetError());
    }

    // The text has the same number in each date system.
    [TestCase("EDATE(\"43904\",0)", 43904)]
    [TestCase("EDATE(\"12:00\",0)", 0)]
    [TestCase("EOMONTH(\"0\",0)", 30)]
    [TestCase("YEARFRAC(\"0\",\"365\",3)", 1)]
    [TestCase("YEARFRAC(0,\"365\",3)", 1)]
    [Issue("333")]
    public void Text_without_a_date_has_its_number(string formula, double expected)
    {
        using var wb = CreateWorkbook();

        Assert.AreEqual(expected, wb.Evaluate(formula).GetNumber(), 1e-10);
    }

    [TestCase("TEXT(0,\"yyyy-mm-dd\")", "1904-01-01")]
    [TestCase("TEXT(DATE(2020,1,1),\"yyyy-mm-dd\")", "2020-01-01")]
    [TestCase("TEXT(\"2020-01-01\",\"dddd\")", "Wednesday")]
    [TestCase("TEXT(1.5,\"[h]:mm\")", "36:00")]
    [TestCase("TEXT(-1,\"yyyy-mm-dd\")", "-1904-01-02")]
    [TestCase("TEXT(-1.5,\"[h]:mm\")", "-36:00")]
    [TestCase("TEXT(-1.5,\"0.0\")", "-1.5")]
    [Issue("333")]
    public void Format_function_uses_serial_dates_from_1904(string formula, string expected)
    {
        using var wb = CreateWorkbook();

        Assert.AreEqual(expected, wb.Evaluate(formula).GetText());
    }

    [Test]
    [Issue("333")]
    public void Clock_functions_use_serial_dates_from_1904()
    {
        using var wb = new XLWorkbook(new LoadOptions { TimeProvider = new FixedTimeProvider() }) { Use1904DateSystem = true };

        Assert.AreEqual(42369, wb.Evaluate("TODAY()").GetNumber());
        Assert.AreEqual(42369.75, wb.Evaluate("NOW()").GetNumber());
        Assert.AreEqual(42369 + 185, wb.Evaluate("\"4-Jul\"+0").GetNumber());
    }

    [Test]
    [Issue("333")]
    public void Evaluation_without_a_workbook_uses_the_1900_date_system()
    {
        Assert.AreEqual(43831, XLWorkbook.EvaluateExpr("DATE(2020,1,1)").GetNumber());
    }

    [Test]
    [Issue("333")]
    public void Formula_reads_the_serial_number_of_a_cell()
    {
        using var wb = CreateWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = Date.AddHours(6);
        ws.Cell("A2").Value = TimeSpan.FromHours(36);
        ws.Cell("A3").Value = 42369;
        ws.Cell("A4").Value = new DateTime(1903, 12, 31, 12, 0, 0);
        wb.DefinedNames.Add("Start", "Sheet1!$A$1");

        Assert.AreEqual(42369.25, ws.Evaluate("A1").GetNumber());
        Assert.AreEqual(2020, ws.Evaluate("YEAR(A1)").GetNumber());
        Assert.AreEqual(2020, ws.Evaluate("YEAR(Start)").GetNumber());
        Assert.AreEqual(1.5, ws.Evaluate("A2*1").GetNumber());
        Assert.AreEqual(2020, ws.Evaluate("YEAR(A3)").GetNumber());
        Assert.AreEqual(true, ws.Evaluate("INT(A1)=DATE(2020,1,1)").GetBoolean());
        Assert.AreEqual(-0.5, ws.Evaluate("A4*1").GetNumber());
        Assert.AreEqual(42369, ws.Evaluate("MAX(INT(A1),A3)").GetNumber());

        // The API gives the same values as in the 1900 date system.
        Assert.AreEqual(Date.AddHours(6), ws.Cell("A1").GetDateTime());
        Assert.AreEqual(Date.AddHours(6), ws.Cell("A1").GetValue<DateTime>());
        Assert.AreEqual(43831.25, ws.Cell("A1").GetValue<double>());
    }

    [Test]
    [Issue("333")]
    public void Criteria_with_a_date_match_cells_with_a_date()
    {
        using var wb = CreateWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = "Day";
        ws.Cell("A2").Value = Date;
        ws.Cell("A3").Value = Date.AddDays(1);
        ws.Cell("A4").FormulaA1 = "A3+1";
        ws.Cell("C1").Value = "Day";
        ws.Cell("C2").Value = ">2020-01-01";

        Assert.AreEqual(1, ws.Evaluate("COUNTIF(A2:A4,\"2020-01-01\")").GetNumber());
        Assert.AreEqual(2, ws.Evaluate("COUNTIF(A2:A4,\">2020-01-01\")").GetNumber());
        Assert.AreEqual(2, ws.Evaluate("COUNTIF(A2:A4,\">\"&A2)").GetNumber());
        Assert.AreEqual(42370 + 42371, ws.Evaluate("DSUM(A1:A4,1,C1:C2)").GetNumber());
        Assert.AreEqual(3, ws.Evaluate("MATCH(DATE(2020,1,3),A2:A4,0)").GetNumber());
    }

    [Test]
    [Issue("333")]
    public void Date_result_is_saved_in_the_date_system_of_the_workbook()
    {
        using var wb = CreateWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").FormulaA1 = "DATE(2020,1,1)";
        ws.Cell("A2").FormulaA1 = "DATE(2020,1,1)";
        ws.Cell("A2").Style.NumberFormat.Format = "yyyy-mm-dd";
        ws.Cell("A3").FormulaA1 = "DATE(1904,1,1)-0.5";
        ws.Cell("A3").Style.NumberFormat.Format = "yyyy-mm-dd";

        Assert.AreEqual(42369, ws.Cell("A2").Value.GetNumber());
        Assert.AreEqual(Date, ws.Cell("A2").GetValue<DateTime>());
        Assert.AreEqual("2020-01-01", ws.Cell("A2").GetFormattedString());

        using var stream = SaveWithResults(wb);
        CollectionAssert.AreEqual(new[] { "42369", "42369", "-0.5" }, ReadValues(stream));

        using var loaded = new XLWorkbook(stream);
        var loadedSheet = loaded.Worksheet(1);
        loadedSheet.Cell("B2").FormulaA1 = "A2+1";
        Assert.AreEqual(42369, loadedSheet.Cell("A1").CachedValue.GetNumber());
        Assert.AreEqual(Date, loadedSheet.Cell("A2").CachedValue.GetDateTime());
        Assert.AreEqual(new DateTime(1903, 12, 31, 12, 0, 0), loadedSheet.Cell("A3").CachedValue.GetDateTime());

        // The formula reads the value of the file, because a load does not calculate the cell A2.
        Assert.IsFalse(loadedSheet.Cell("A2").NeedsRecalculation);
        Assert.AreEqual(42370, loadedSheet.Cell("B2").Value.GetNumber());
        using var secondSave = SaveWithResults(loaded);
        CollectionAssert.AreEqual(new[] { "42369", "42369", "42370", "-0.5" }, ReadValues(secondSave));
    }

    [TestCase(43904.1, "yyyy-mm-dd hh:mm", "43904.1")]
    [TestCase(0.1, "yyyy-mm-dd", "0.1")]
    [TestCase(-0.25, "yyyy-mm-dd", "-0.25")]
    [TestCase(-1.25, "yyyy-mm-dd", "-1.25")]
    [TestCase(3000000, "yyyy-mm-dd", "3000000")]
    [TestCase(-1, "0", "-1")]
    [Issue("333")]
    public void Number_of_a_file_keeps_its_value_after_a_load_and_a_save(double number, string format, string expected)
    {
        using var wb = CreateWorkbook();
        var cell = wb.AddWorksheet().Cell("A1");
        cell.Value = number;
        cell.Style.NumberFormat.Format = format;
        using var stream = PackageEditor.Save(wb);
        using var loaded = new XLWorkbook(stream);
        Assert.AreEqual(number, loaded.Worksheet(1).Evaluate("A1*1").GetNumber(), 1e-7);

        using var secondSave = PackageEditor.Save(loaded);

        CollectionAssert.AreEqual(new[] { expected }, ReadValues(secondSave));
    }

    [TestCase(true)]
    [TestCase(false)]
    [Issue("333")]
    public void Number_after_the_last_date_does_not_stop_the_save_and_the_calculation(bool use1904DateSystem)
    {
        using var wb = new XLWorkbook { Use1904DateSystem = use1904DateSystem };
        var cell = wb.AddWorksheet().Cell("A1");
        cell.Value = 3000000;
        cell.Style.NumberFormat.Format = "yyyy-mm-dd";
        using var stream = PackageEditor.Save(wb);

        using var loaded = new XLWorkbook(stream);

        Assert.AreEqual(3000001, loaded.Worksheet(1).Evaluate("A1+1").GetNumber());
        Assert.AreEqual(XLError.NumberInvalid, loaded.Worksheet(1).Evaluate("YEAR(A1)").GetError());
        using var secondSave = PackageEditor.Save(loaded);
        CollectionAssert.AreEqual(new[] { "3000000" }, ReadValues(secondSave));
    }

    // An OLE Automation date starts at 0100-01-01, so the save can't write the time of the day before it.
    [TestCase(-658896.5)]
    [TestCase(-658896.000001)]
    [TestCase(-658897)]
    [Issue("333")]
    public void Number_before_the_first_date_stays_a_number_after_a_load(double number)
    {
        using var wb = CreateWorkbook();
        var cell = wb.AddWorksheet().Cell("A1");
        cell.Value = number;
        cell.Style.NumberFormat.Format = "yyyy-mm-dd";
        using var stream = PackageEditor.Save(wb);

        using var loaded = new XLWorkbook(stream);

        Assert.AreEqual(number, loaded.Worksheet(1).Cell("A1").GetDouble());
        Assert.IsFalse(loaded.Worksheet(1).Cell("A1").TryGetValue(out DateTime _));
        using var secondSave = PackageEditor.Save(loaded);
        CollectionAssert.AreEqual(new[] { number.ToString(CultureInfo.InvariantCulture) }, ReadValues(secondSave));
    }

    [Test]
    [Issue("333")]
    public void First_date_of_the_automation_dates_is_a_date_after_a_load()
    {
        using var wb = CreateWorkbook();
        var cell = wb.AddWorksheet().Cell("A1");
        cell.Value = -658896;
        cell.Style.NumberFormat.Format = "yyyy-mm-dd";
        using var stream = PackageEditor.Save(wb);

        using var loaded = new XLWorkbook(stream);

        Assert.AreEqual(new DateTime(100, 1, 1), loaded.Worksheet(1).Cell("A1").GetDateTime());
        Assert.AreEqual(new DateTime(100, 1, 1), loaded.Worksheet(1).Cell("A1").GetValue<DateTime>());
        using var secondSave = PackageEditor.Save(loaded);
        CollectionAssert.AreEqual(new[] { "-658896" }, ReadValues(secondSave));
    }

    [TestCase(-1, "yyyy-mm-dd", "-1904-01-02")]
    [TestCase(-1.25, "yyyy-mm-dd hh:mm", "-1904-01-02 06:00")]
    [TestCase(-1462, "yyyy-mm-dd", "-1908-01-02")]
    [TestCase(42369, "yyyy-mm-dd", "2020-01-01")]
    [Issue("333")]
    public void Text_of_a_cell_is_the_same_before_a_save_and_after_a_load(double number, string format, string expected)
    {
        using var wb = CreateWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = "Day";
        ws.Cell("A2").Value = number;
        ws.Cell("A2").Style.NumberFormat.Format = format;
        ws.Column(1).AdjustToContents();
        ws.Range("A1:A2").SetAutoFilter().Column(1).AddFilter(expected);
        Assert.AreEqual(expected, ws.Cell("A2").GetFormattedString());
        Assert.AreEqual(expected, ws.Evaluate($"TEXT(A2,\"{format}\")").GetText());
        Assert.IsFalse(ws.Row(2).IsHidden);

        using var stream = PackageEditor.Save(wb);
        using var loaded = new XLWorkbook(stream);
        var loadedSheet = loaded.Worksheet(1);

        Assert.IsTrue(loadedSheet.Cell("A2").Value.IsDateTime);
        Assert.AreEqual(expected, loadedSheet.Cell("A2").GetFormattedString());
        Assert.AreEqual(expected, loadedSheet.Evaluate($"TEXT(A2,\"{format}\")").GetText());
        loadedSheet.AutoFilter.Reapply();
        Assert.IsFalse(loadedSheet.Row(2).IsHidden);
        loadedSheet.Column(1).AdjustToContents();
        Assert.AreEqual(ws.Column(1).Width, loadedSheet.Column(1).Width, 0.01);
    }

    [Test]
    [Issue("333")]
    public void Text_of_a_date_before_1904_has_the_number_of_the_file()
    {
        using var wb = CreateWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = new DateTime(1903, 12, 31);
        ws.Cell("A1").Style.NumberFormat.Format = "0";

        Assert.AreEqual("-1", ws.Cell("A1").GetFormattedString());
        Assert.AreEqual("-1", ws.Evaluate("TEXT(A1,\"0\")").GetText());
        using var stream = PackageEditor.Save(wb);
        CollectionAssert.AreEqual(new[] { "-1" }, ReadValues(stream));
    }

    [Test]
    [Issue("333")]
    public void Text_of_a_cell_uses_the_date_system()
    {
        using var wb = CreateWorkbook();
        var ws = wb.AddWorksheet();
        ws.Column(1).Style.NumberFormat.Format = "yyyy-mm-dd";
        ws.Cell("A1").Value = Date;
        ws.Cell("A2").Value = 42369;
        ws.Cell("A3").Value = -1;
        ws.Cell("A4").Value = new DateTime(1900, 3, 1);
        ws.Cell("A5").Value = Date;
        ws.Cell("A5").Style.NumberFormat.Format = "0";

        CollectionAssert.AreEqual(
            new[] { "2020-01-01", "2020-01-01", "-1904-01-02", "-1907-11-02", "42369" },
            ws.Column(1).CellsUsed().Select(static cell => cell.GetFormattedString()));
    }

    [Test]
    [Issue("333")]
    public void Change_of_the_date_system_calculates_the_formulas_again()
    {
        using var stream = new MemoryStream();
        using (var original = new XLWorkbook())
        {
            var originalSheet = original.AddWorksheet();
            originalSheet.Cell("A1").Value = Date;
            originalSheet.Cell("B1").FormulaA1 = "A1*1";
            originalSheet.Cell("C1").Value = 43831;
            original.SaveAs(stream, new SaveOptions { EvaluateFormulasBeforeSaving = true });
        }

        using var wb = new XLWorkbook(stream);
        var ws = wb.Worksheet(1);
        Assert.AreEqual(43831, ws.Cell("B1").Value.GetNumber());

        wb.Use1904DateSystem = false;
        Assert.IsFalse(ws.Cell("B1").NeedsRecalculation);

        wb.Use1904DateSystem = true;
        Assert.AreEqual(42369, ws.Cell("B1").Value.GetNumber());
        Assert.AreEqual(Date, ws.Cell("A1").GetDateTime());
        Assert.AreEqual(43831, ws.Cell("C1").GetDouble());

        wb.SetUse1904DateSystem(false);
        Assert.AreEqual(43831, ws.Cell("B1").Value.GetNumber());
    }

    [Test]
    [Issue("333")]
    public void Calculation_uses_the_culture_of_its_start()
    {
        var culture = CultureInfo.CurrentCulture;
        using var wb = CreateWorkbook();
        try
        {
            // The calculation engine keeps the culture of its creation. A change of the date system must not create it.
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo("de-DE");

            Assert.AreEqual("1,5", wb.Evaluate("1.5&\"\"").GetText());
        }
        finally
        {
            CultureInfo.CurrentCulture = culture;
        }
    }

    [TestCase(true, 43831)]
    [TestCase(false, 42369)]
    [Issue("333")]
    public void Copy_of_a_sheet_keeps_the_dates_in_a_workbook_with_a_different_date_system(bool isSource1904, double expected)
    {
        using var source = new XLWorkbook { Use1904DateSystem = isSource1904 };
        var sourceSheet = source.AddWorksheet();
        sourceSheet.Cell("A1").Value = Date;
        sourceSheet.Cell("B1").FormulaA1 = "A1*1";
        sourceSheet.Cell("C1").Value = 1000;
        Assert.AreEqual(isSource1904 ? 42369 : 43831, sourceSheet.Cell("B1").Value.GetNumber());

        using var target = new XLWorkbook { Use1904DateSystem = !isSource1904 };
        var ws = sourceSheet.CopyTo(target, "Copy");

        Assert.AreEqual(Date, ws.Cell("A1").GetDateTime());
        Assert.AreEqual(expected, ws.Cell("B1").Value.GetNumber());
        Assert.AreEqual(1000, ws.Cell("C1").GetDouble());
        using var stream = SaveWithResults(target);
        CollectionAssert.AreEqual(new[] { expected.ToString(CultureInfo.InvariantCulture), expected.ToString(CultureInfo.InvariantCulture), "1000" }, ReadValues(stream));
    }

    [Test]
    [Issue("333")]
    public void Leap_day_of_1900_has_a_serial_date_in_a_workbook_with_the_1904_date_system()
    {
        // Only the 1900 date system has the day, and a DateTime can't have it.
        using var original = new XLWorkbook();
        original.AddWorksheet().Cell("A1").Value = 60;
        original.Worksheet(1).Cell("A1").Style.NumberFormat.Format = "yyyy-mm-dd";
        using var stream = PackageEditor.Save(original);
        using var source = new XLWorkbook(stream);
        using var target = CreateWorkbook();

        source.Worksheet(1).CopyTo(target, "Copy");

        using var secondSave = PackageEditor.Save(target);
        CollectionAssert.AreEqual(new[] { "-1402" }, ReadValues(secondSave));
    }

    [Test]
    [Issue("333")]
    public void Filter_compares_a_date_with_the_result_of_a_formula()
    {
        using var wb = CreateWorkbook();
        var ws = CreateDates(wb);
        var column = ws.Range("A1:A5").SetAutoFilter().Column(1);

        column.EqualOrGreaterThan(Date.AddDays(1));
        CollectionAssert.AreEqual(new[] { 3, 4, 5 }, GetVisibleRows(ws));

        column.GreaterThan(42370);
        CollectionAssert.AreEqual(new[] { 4, 5 }, GetVisibleRows(ws));

        column.NotEqualTo("2020-01-03");
        CollectionAssert.AreEqual(new[] { 2, 3, 5 }, GetVisibleRows(ws));

        column.Bottom(2, XLTopBottomType.Items);
        CollectionAssert.AreEqual(new[] { 2, 3 }, GetVisibleRows(ws));

        column.AboveAverage();
        CollectionAssert.AreEqual(new[] { 4, 5 }, GetVisibleRows(ws));
        Assert.AreEqual(42370.5, column.DynamicValue);

        column.BelowAverage();
        CollectionAssert.AreEqual(new[] { 2, 3 }, GetVisibleRows(ws));

        column.Clear();
        column.AddDateGroupFilter(Date.AddDays(3), XLDateTimeGrouping.Day);
        CollectionAssert.AreEqual(new[] { 5 }, GetVisibleRows(ws));

        column.Clear();
        column.AddFilter("2020-01-02");
        CollectionAssert.AreEqual(new[] { 3 }, GetVisibleRows(ws));
    }

    /// <summary>
    /// A cell can have a <c>DateTime</c> before the first day of the date system. Its serial date is negative.
    /// </summary>
    [Test]
    [Issue("333")]
    public void Filter_finds_a_date_before_1904()
    {
        using var wb = CreateWorkbook();
        var ws = CreateDates(wb);
        ws.Cell("A2").Value = new DateTime(1903, 12, 31, 6, 0, 0);
        ws.Cell("A3").Value = new DateTime(1900, 1, 1);
        var column = ws.Range("A1:A5").SetAutoFilter().Column(1);

        column.NotEqualTo("1903-12-31 06:00");
        CollectionAssert.AreEqual(new[] { 3, 4, 5 }, GetVisibleRows(ws));

        column.GreaterThan(new DateTime(1903, 12, 31));
        CollectionAssert.AreEqual(new[] { 2, 4, 5 }, GetVisibleRows(ws));

        using var loaded = new XLWorkbook(PackageEditor.Save(wb));
        loaded.Worksheet(1).AutoFilter.Reapply();
        CollectionAssert.AreEqual(new[] { 2, 4, 5 }, GetVisibleRows(loaded.Worksheet(1)));
    }

    /// <summary>
    /// The 1900 date system counts the day 1900-02-29, but the days of a <c>DateTime</c> do not have it.
    /// </summary>
    [TestCase("1900-01-01")]
    [TestCase("1900-01-31")]
    [TestCase("1900-02-28")]
    [TestCase("1900-03-01")]
    [Issue("333")]
    public void Filter_finds_a_date_before_march_1900(string date)
    {
        using var wb = CreateWorkbook();
        var ws = CreateDates(wb);
        var day = DateTime.Parse(date, CultureInfo.InvariantCulture);
        ws.Cell("A2").Value = day;
        ws.Cell("A3").Value = day.AddDays(1);
        var column = ws.Range("A1:A5").SetAutoFilter().Column(1);

        column.NotEqualTo(date);
        CollectionAssert.AreEqual(new[] { 3, 4, 5 }, GetVisibleRows(ws));

        column.GreaterThan(day);
        CollectionAssert.AreEqual(new[] { 3, 4, 5 }, GetVisibleRows(ws));

        using var loaded = new XLWorkbook(PackageEditor.Save(wb));
        loaded.Worksheet(1).AutoFilter.Reapply();
        CollectionAssert.AreEqual(new[] { 3, 4, 5 }, GetVisibleRows(loaded.Worksheet(1)));
    }

    [Test]
    [Issue("333")]
    public void Date_group_filter_finds_a_formula_with_a_date_before_1904()
    {
        using var wb = CreateWorkbook();
        var ws = CreateDates(wb);
        ws.Cell("A2").FormulaA1 = "EDATE(DATE(1904,1,31),-1)";
        ws.Cell("A2").Style.NumberFormat.Format = "yyyy-mm-dd";

        ws.Range("A1:A5").SetAutoFilter().Column(1).AddDateGroupFilter(new DateTime(1903, 12, 31), XLDateTimeGrouping.Day);

        CollectionAssert.AreEqual(new[] { 2 }, GetVisibleRows(ws));
    }

    [TestCase("42370", new[] { 4, 5 })]
    [TestCase("2020-01-02", new[] { 4, 5 })]
    [TestCase("01/01/1903 00:00:00", new[] { 2, 3, 4, 5 })]
    [TestCase("text", new int[0])]
    [Issue("333")]
    public void Filter_of_a_file_has_a_serial_date_from_1904(string filterValue, int[] expectedRows)
    {
        using var wb = CreateWorkbook();
        CreateDates(wb).Range("A1:A5").SetAutoFilter().Column(1).GreaterThan(12345);
        using var stream = PackageEditor.Edit(PackageEditor.Save(wb), SheetPath, xml => xml.Replace("12345", filterValue, StringComparison.Ordinal));
        using var loaded = new XLWorkbook(stream);
        var ws = loaded.Worksheet(1);

        ws.AutoFilter.Reapply();

        CollectionAssert.AreEqual(expectedRows, GetVisibleRows(ws));
    }

    [Test]
    [Issue("333")]
    public void Sort_compares_a_date_with_the_result_of_a_formula()
    {
        using var wb = CreateWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = Date.AddDays(1);
        ws.Cell("A2").Value = 42369;
        ws.Cell("A3").Value = 42371;

        ws.Range("A1:A3").Sort();
        Assert.AreEqual(42369, ws.Cell("A1").GetDouble());
        Assert.AreEqual(Date.AddDays(1), ws.Cell("A2").GetDateTime());

        ws.Range("A1:C1").Value = 42371;
        ws.Cell("B1").Value = Date;
        ws.Range("A1:C1").SortLeftToRight();
        Assert.AreEqual(Date, ws.Cell("A1").GetDateTime());
    }

    [TestCase(true, "42369", "42399")]
    [TestCase(false, "43831", "43861")]
    [Issue("333")]
    public void Data_validation_has_serial_dates_of_the_date_system(bool use1904DateSystem, string minValue, string maxValue)
    {
        using var wb = new XLWorkbook { Use1904DateSystem = use1904DateSystem };
        var validation = wb.AddWorksheet().Cell("A1").CreateDataValidation();

        validation.Date.Between(Date, new DateTime(2020, 1, 31));

        Assert.AreEqual(minValue, validation.MinValue);
        Assert.AreEqual(maxValue, validation.MaxValue);
    }

    [TestCase(true)]
    [TestCase(false)]
    [Issue("333")]
    public void Pivot_cache_has_the_dates_of_values_and_formulas(bool use1904DateSystem)
    {
        using var wb = new XLWorkbook { Use1904DateSystem = use1904DateSystem };
        var ws = CreateDates(wb);
        ws.PivotTables.Add("Pivot", ws.Cell("D1"), ws.Range("A1:A5")).RowLabels.Add("Day");

        using var stream = PackageEditor.Save(wb);

        var items = PackageEditor.Read(stream, "pivotCache/pivotCacheDefinition1.xml").Descendants().Single(static x => x.Name.LocalName == "sharedItems");
        Assert.AreEqual("2020-01-01T00:00:00", items.Attribute("minDate")!.Value);
        Assert.AreEqual("2020-01-04T00:00:00", items.Attribute("maxDate")!.Value);
    }

    [TestCase(3000000, "2020-01-01T00:00:00", "9999-12-31T00:00:00")]
    [TestCase(-3000000, "0100-01-01T00:00:00", "2020-01-04T00:00:00")]
    [Issue("333")]
    public void Pivot_cache_has_the_nearest_date_for_a_number_that_is_not_a_date(double number, string minDate, string maxDate)
    {
        using var wb = CreateWorkbook();
        var ws = CreateDates(wb);
        ws.Cell("A6").Value = number;
        ws.PivotTables.Add("Pivot", ws.Cell("D1"), ws.Range("A1:A6")).RowLabels.Add("Day");

        using var stream = PackageEditor.Save(wb);

        var items = PackageEditor.Read(stream, "pivotCache/pivotCacheDefinition1.xml").Descendants().Single(static x => x.Name.LocalName == "sharedItems");
        Assert.AreEqual(minDate, items.Attribute("minDate")!.Value);
        Assert.AreEqual(maxDate, items.Attribute("maxDate")!.Value);
    }

    /// <summary>
    /// Two cells with a date and two cells with a formula. The days are 2020-01-01 to 2020-01-04.
    /// </summary>
    private static IXLWorksheet CreateDates(XLWorkbook wb)
    {
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = "Day";
        ws.Cell("A2").Value = Date;
        ws.Cell("A3").Value = Date.AddDays(1);
        ws.Cell("A4").FormulaA1 = "DATE(2020,1,3)";
        ws.Cell("A5").FormulaA1 = "A4+1";
        ws.Range("A2:A5").Style.NumberFormat.Format = "yyyy-mm-dd";
        ws.RecalculateAllFormulas();
        return ws;
    }

    private static List<int> GetVisibleRows(IXLWorksheet ws)
    {
        return Enumerable.Range(2, 4).Where(row => !ws.Row(row).IsHidden).ToList();
    }

    private static MemoryStream SaveWithResults(XLWorkbook wb)
    {
        var stream = new MemoryStream();
        wb.SaveAs(stream, new SaveOptions { EvaluateFormulasBeforeSaving = true });
        return stream;
    }

    private static string[] ReadValues(MemoryStream stream)
    {
        return PackageEditor.Read(stream, SheetPath).Descendants().Where(static x => x.Name.LocalName == "v").Select(static x => x.Value).ToArray();
    }

    private static XLWorkbook CreateWorkbook() => new() { Use1904DateSystem = true };

    private sealed class FixedTimeProvider : TimeProvider
    {
        public override TimeZoneInfo LocalTimeZone => TimeZoneInfo.Utc;

        public override DateTimeOffset GetUtcNow() => new(Date.AddHours(18), TimeSpan.Zero);
    }
}
