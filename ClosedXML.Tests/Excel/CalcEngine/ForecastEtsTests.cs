using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Threading;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

[TestFixture]
[Issue("20")]
public class ForecastEtsTests
{
    private const string Values = "{3;1;4;1;5;9}";

    private const string Line = "{1;2;3;4;5;6}";

    /// <summary>
    /// The file has formulas and the results that Excel gave for them. The results are from the project DnaCalc. The last two
    /// digits can be different, because Excel calculates with 80 bits.
    /// </summary>
    [TestCase("FORECAST.ETS")]
    [TestCase("FORECAST.ETS.CONFINT")]
    [TestCase("FORECAST.ETS.SEASONALITY")]
    [TestCase("FORECAST.ETS.STAT")]
    public void Results_are_the_recorded_results_of_Excel(string function)
    {
        using var stream = TestHelper.GetStreamFromResource(TestHelper.GetResourcePath(@"Other\Formulas\ForecastEts.txt"));
        using var reader = new StreamReader(stream);
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var count = 0;
        var differences = new List<string>();
        while (reader.ReadLine() is { } line)
        {
            var (formula, expected) = line.Split('\t') is [var first, var second] ? (first, second) : throw new InvalidDataException(line);
            if (!formula.StartsWith(function + "(", StringComparison.Ordinal))
                continue;

            count++;
            var actual = ws.Evaluate(formula);
            var isEqual = double.TryParse(expected, CultureInfo.InvariantCulture, out var number)
                ? actual.IsNumber && Math.Abs(actual.GetNumber() - number) <= 1e-12 * Math.Abs(number)
                : actual.IsError && actual.ToString(CultureInfo.InvariantCulture) == expected;
            if (!isEqual)
                differences.Add($"{formula}: {actual} and not {expected}");
        }

        Assert.That(count, Is.GreaterThan(10));
        Assert.That(differences, Is.Empty);
    }

    // Recorded results of Excel.
    [TestCase(7, 8.845371484715333)]
    [TestCase(6, 7.526042040490438)]
    [TestCase(5, 6.206712596265545)]
    [TestCase(1, 0.9293948193659652)]
    public void Target_in_the_timeline_gives_the_line_of_the_model(double target, double expected)
    {
        AssertNumber($"FORECAST.ETS({target},{Values},{Line})", expected);
        AssertNumber($"FORECAST.ETS({2 * target},{Values},{{2;4;6;8;10;12}})", expected);
    }

    [Test]
    public void Target_between_two_points_is_on_a_line()
    {
        AssertNumber($"FORECAST.ETS(7.5,{Values},{Line})-(FORECAST.ETS(7,{Values},{Line})+FORECAST.ETS(8,{Values},{Line}))/2", 0);
        AssertNumber($"FORECAST.ETS(7.0009,{Values},{Line})-FORECAST.ETS(7,{Values},{Line})", 0);
    }

    [TestCase("FORECAST.ETS(0,{3;1;4;1;5;9},{1;2;3;4;5;6})")]
    [TestCase("FORECAST.ETS(1E+300,{3;1;4;1;5;9},{1;2;3;4;5;6})")]
    [TestCase("FORECAST.ETS(-1E+300,{3;1;4;1;5;9},{1;2;3;4;5;6})")]
    [TestCase("FORECAST.ETS(0,{1;2;3;4},{0;366;731;1096})")] // One year before the first time
    [TestCase("FORECAST.ETS(0,{1;2},{0;366})")]
    [TestCase("FORECAST.ETS.CONFINT(6,{3;1;4;1;5;9},{1;2;3;4;5;6})")]
    [TestCase("FORECAST.ETS.CONFINT(4.5,{3;1;4;1;5;9},{1;2;3;4;5;6})")]
    [TestCase("FORECAST.ETS.CONFINT(0,{3;1;4;1;5;9},{1;2;3;4;5;6})")]
    public void Target_out_of_range_is_an_error(string formula)
    {
        Assert.AreEqual(XLError.NumberInvalid, XLWorkbook.EvaluateExpr(formula));
    }

    [Test]
    public void Confidence_interval_is_zero_before_the_last_point_and_wider_for_a_later_target()
    {
        AssertNumber($"FORECAST.ETS.CONFINT(5.5,{Values},{Line})", 0);
        var near = (double)XLWorkbook.EvaluateExpr($"FORECAST.ETS.CONFINT(7,{Values},{Line})");
        var middle = (double)XLWorkbook.EvaluateExpr($"FORECAST.ETS.CONFINT(7.5,{Values},{Line},0.95)");
        var far = (double)XLWorkbook.EvaluateExpr($"FORECAST.ETS.CONFINT(8,{Values},{Line},,1,1,1)");
        Assert.That(near, Is.GreaterThan(0).And.LessThan(middle));
        Assert.That(middle, Is.LessThan(far));
        AssertNumber($"FORECAST.ETS.CONFINT(7,{Values},{Line},0)", 0);
        AssertNumber($"FORECAST.ETS.CONFINT(7,{Values},{Line},0.9999999999999999)/SQRT(FORECAST.ETS.CONFINT(6.5,{Values},{Line},0.9999999999999999)^2*2)", 1);
    }

    [TestCase("FORECAST.ETS(7,{1;2;3;4;5;6},{1;2;3;4;5;6},-1)")]
    [TestCase("FORECAST.ETS(7,{1;2;3;4;5;6},{1;2;3;4;5;6},1.5)")]
    [TestCase("FORECAST.ETS(7,{1;2;3;4;5;6},{1;2;3;4;5;6},8785)")]
    [TestCase("FORECAST.ETS(7,{1;2;3;4;5;6},{1;2;3;4;5;6},1,2)")]
    [TestCase("FORECAST.ETS(7,{1;2;3;4;5;6},{1;2;3;4;5;6},1,0.5)")]
    [TestCase("FORECAST.ETS(7,{1;2;3;4;5;6},{1;2;3;4;5;6},1,1,0)")]
    [TestCase("FORECAST.ETS(7,{1;2;3;4;5;6},{1;2;3;4;5;6},1,1,8)")]
    [TestCase("FORECAST.ETS(7,{1;2;3;4;5;6},{1;2;3;4;5;6},1,1,1.5)")]
    [TestCase("FORECAST.ETS.CONFINT(7,{1;2;3;4;5;6},{1;2;3;4;5;6},1)")]
    [TestCase("FORECAST.ETS.CONFINT(7,{1;2;3;4;5;6},{1;2;3;4;5;6},-0.1)")]
    [TestCase("FORECAST.ETS.SEASONALITY({1;2;3;4;5;6},{1;2;3;4;5;6},2)")]
    [TestCase("FORECAST.ETS.SEASONALITY({1;2;3;4;5;6},{1;2;3;4;5;6},1,8)")]
    [TestCase("FORECAST.ETS.STAT({1;2;3;4;5;6},{1;2;3;4;5;6},0)")]
    [TestCase("FORECAST.ETS.STAT({1;2;3;4;5;6},{1;2;3;4;5;6},9)")]
    [TestCase("FORECAST.ETS.STAT({1;2;3;4;5;6},{1;2;3;4;5;6},1.5)")]
    public void Option_out_of_range_is_an_error(string formula)
    {
        Assert.AreEqual(XLError.NumberInvalid, XLWorkbook.EvaluateExpr(formula));
    }

    // Recorded results of Excel. A3 has #N/A and A4 has #DIV/0!.
    [TestCase("FORECAST.ETS(A3,A4,{1;2;3;4;5;6},1,1,1)", XLError.NoValueAvailable)]
    [TestCase("FORECAST.ETS(\"x\",A4,{1;2;3;4;5;6},1,1,1)", XLError.IncompatibleValue)]
    [TestCase("FORECAST.ETS(7,A3,{1;2;3;4;5;6},A4,1,1)", XLError.DivisionByZero)]
    [TestCase("FORECAST.ETS(7,{1;2;3;4;5;6},A4,1,\"x\",1)", XLError.IncompatibleValue)]
    [TestCase("FORECAST.ETS(7,{1;2;3;4;5;6},{1;2;3;4;5;6},A3,A4,1)", XLError.NoValueAvailable)]
    [TestCase("FORECAST.ETS(7,{1;2;3;4;5;6},{1;2;3;4;5;6},-3,1,A4)", XLError.DivisionByZero)]
    [TestCase("FORECAST.ETS(7,A4,{1;2;3;4;5;6},1,1,1)", XLError.NoValueAvailable)]
    [TestCase("FORECAST.ETS(7,{1;#N/A;3},{1;#DIV/0!;3},1,1,1)", XLError.NoValueAvailable)]
    [TestCase("FORECAST.ETS(7,{#N/A;2;3},{1;2;#DIV/0!},1,1,1)", XLError.NoValueAvailable)]
    [TestCase("FORECAST.ETS(7,A3,A3,1,1,1)", XLError.DivisionByZero)]
    [TestCase("FORECAST.ETS(7,A3,A3,-1,1,1)", XLError.NumberInvalid)]
    [TestCase("FORECAST.ETS(7,NA(),1/0,1,1,1)", XLError.NoValueAvailable)]
    [TestCase("FORECAST.ETS(7,1,NA(),1,1,1)", XLError.NoValueAvailable)]
    [TestCase("FORECAST.ETS.CONFINT(\"x\",{1;2;3;4;5;6},{1;2;3;4;5;6},A4,1,1,1)", XLError.IncompatibleValue)]
    [TestCase("FORECAST.ETS.CONFINT(7,A3,{1;2;3;4;5;6},A4,1,1,1)", XLError.DivisionByZero)]
    [TestCase("FORECAST.ETS.CONFINT(7,{1;2;#N/A},{1;#DIV/0!;3},0.95,1,1,1)", XLError.DivisionByZero)]
    [TestCase("FORECAST.ETS.SEASONALITY(A4,{1;2;3;4;5;6},1,\"x\")", XLError.IncompatibleValue)]
    [TestCase("FORECAST.ETS.SEASONALITY({1;2;#N/A},{1;#DIV/0!;3},1,1)", XLError.DivisionByZero)]
    [TestCase("FORECAST.ETS.STAT({1;2;3;4;5;6},{1;2;3;4;5;6},1,1,-3,A4)", XLError.DivisionByZero)]
    [TestCase("FORECAST.ETS.STAT({1;2;3;4;5;6},{1;2;3;4;5;6},A3,1,1,A4)", XLError.NoValueAvailable)]
    [TestCase("FORECAST.ETS.STAT(A3,A3,1,1,1,1)", XLError.DivisionByZero)]
    public void Errors_have_the_priority_of_Excel(string formula, XLError expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A3").Value = XLError.NoValueAvailable;
        ws.Cell("A4").Value = XLError.DivisionByZero;

        Assert.AreEqual(expected, ws.Evaluate(formula));
    }

    [TestCase("FORECAST.ETS(7,,{1;2;3})", XLError.IncompatibleValue)]
    [TestCase("FORECAST.ETS(7,{1;2;3},)", XLError.IncompatibleValue)]
    [TestCase("FORECAST.ETS(7,{1;2;3},{1;2})", XLError.NoValueAvailable)]
    [TestCase("FORECAST.ETS(7,{1;2;3},{\"a\";\"b\";3})", XLError.DivisionByZero)]
    [TestCase("FORECAST.ETS(7,{1;2;3},{4;4;4})", XLError.NumberInvalid)]
    [TestCase("FORECAST.ETS(7,{1;2;3},{1;2;9})", XLError.NumberInvalid)]
    [TestCase("FORECAST.ETS(9,{1;2;3;4;5;6},{1;2;3;4;5;10})", XLError.NumberInvalid)]
    public void Timeline_without_a_constant_step_or_with_too_few_points_is_an_error(string formula, XLError expected)
    {
        Assert.AreEqual(expected, XLWorkbook.EvaluateExpr(formula));
    }

    [Test]
    public void Order_of_the_points_does_not_change_the_result()
    {
        AssertNumber($"FORECAST.ETS(7,{{9;4;1;3;5;1}},{{6;3;4;1;5;2}})-FORECAST.ETS(7,{Values},{Line})", 0);
    }

    [Test]
    public void Missing_point_is_between_its_neighbors_or_zero()
    {
        AssertNumber($"FORECAST.ETS(8,{{1;3;2;5;4;6}},{{1;2;3;4;6;7}})-FORECAST.ETS(8,{{1;3;2;5;4.5;4;6}},{{1;2;3;4;5;6;7}})", 0);
        AssertNumber($"FORECAST.ETS(8,{{1;3;2;5;4;6}},{{1;2;3;4;6;7}},,0)-FORECAST.ETS(8,{{1;3;2;5;0;4;6}},{{1;2;3;4;5;6;7}})", 0);
    }

    [TestCase(1, 4)]
    [TestCase(2, 3)]
    [TestCase(3, 3)]
    [TestCase(4, 7)]
    [TestCase(5, 3)]
    [TestCase(6, 2)]
    [TestCase(7, 12)]
    public void Points_with_the_same_time_become_one_point(int aggregation, double value)
    {
        // The other points also have three values with these results.
        var points = string.Join(';', Enumerable.Range(1, 6).SelectMany(time => new[] { 7 * time, 2 * time, 3 * time }));
        var times = string.Join(';', Enumerable.Range(1, 6).SelectMany(time => new[] { time, time, time }));
        var isCount = aggregation is 2 or 3;
        var expected = string.Join(';', Enumerable.Range(1, 6).Select(time => isCount ? value : value * time));

        AssertNumber($"FORECAST.ETS(8,{{{points}}},{{{times}}},1,1,{aggregation})-FORECAST.ETS(8,{{{expected}}},{Line})", 0);
    }

    [Test]
    public void Count_of_all_values_includes_texts_and_logical_values()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new object[] { 1, "a", 5, 2, true, 4, 1, 3, 9 });
        ws.Cell("B1").InsertData(new object[] { 1, 1, 2, 3, 3, 4, 5, 6, 6 });

        AssertNumber(ws, $"FORECAST.ETS(7,A1:A9,B1:B9,1,1,3)-FORECAST.ETS(7,{{2;1;2;1;1;2}},{Line})", 0);
        AssertNumber(ws, $"FORECAST.ETS(7,A1:A9,B1:B9,1,1,2)-FORECAST.ETS(7,{{1;1;1;1;1;2}},{Line})", 0);
    }

    /// <summary>
    /// The project DnaCalc gives these results. It has no recorded result of Excel for these series.
    /// </summary>
    [TestCase("0.46576319;-0.34068573;1.26433707;-0.11;0.22444197;-0.321;-1.37799735;0.758;0.29556436;1.23681219;" +
              "0.536;-1.322;-0.029;-0.742;0.73022225;0.94125172;-0.31;0.82763136;-0.686;-0.057;-0.096;-0.81617426;" +
              "1.233;0.327;0.80010649;-0.04;-1.60309075;0.19592404;-0.18;1.206;0.972", 5)]
    [TestCase("-0.148;-0.777;-0.94124275;-0.63820178;-0.458;-0.75873169;-1.163;-1.079;-0.51831586;-0.08845669;" +
              "-0.16228006;-0.37745207;-0.1533269;0.489;0.93707079;0.81720087;0.49443793;0.556;0.991;1.201;" +
              "0.82610175;0.248;0.06922933;0.295;0.33874401;-0.148;-0.777;-0.941;-0.63820178;-0.45824298;-0.759;" +
              "-1.16309178;-1.079;-0.518;-0.08845669;-0.162;-0.37745207;-0.153;0.4888205;0.937;0.81720087;" +
              "0.49443793;0.556;0.991;1.201;0.826;0.24765587;0.069;0.295;0.339;-0.14787813;-0.77675383;-0.941;" +
              "-0.638;-0.45824298;-0.75873169;-1.16309178;-1.079;-0.51831586;-0.088;-0.162;-0.377", 0)]
    [TestCase("-0.08928791;-0.3331017;1.21097867;2.427;-1.18797846;1.977;2.316;5.127;2.586;2.928;1.566;7.599;3.082;" +
              "4.725;3.999;9.02;7.68425868;8.384;5.18;8.85120082;9.057;8.54379375;9.16409502", 0)]
    public void Short_season_and_half_season_follow_the_correlation(string values, double expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var numbers = values.Split(';').Select(static value => double.Parse(value, CultureInfo.InvariantCulture)).ToArray();
        ws.Cell("A1").InsertData(numbers);
        ws.Cell("B1").InsertData(Enumerable.Range(1, numbers.Length));

        AssertNumber(ws, $"FORECAST.ETS.SEASONALITY(A1:A{numbers.Length},B1:B{numbers.Length})", expected);
    }

    [Test]
    public void Months_of_the_1904_date_system_give_the_same_forecast()
    {
        const string values = "{3;1;4;1;5;9;2;6;5;3;5;8}";
        using var wb1900 = new XLWorkbook();
        using var wb1904 = new XLWorkbook { Use1904DateSystem = true };

        Assert.AreEqual(Forecast(wb1900), Forecast(wb1904));

        static XLCellValue Forecast(XLWorkbook wb)
        {
            var ws = wb.AddWorksheet();
            for (var month = 1; month <= 12; ++month)
                ws.Cell(month, 1).Value = new DateTime(2023, month, 1);

            return ws.Evaluate($"FORECAST.ETS(DATE(2024,2,10),{values},A1:A12,0)");
        }
    }

    [Test]
    public void Timeline_can_end_at_the_last_date([Values(1, 12)] int months, [Values] bool use1904DateSystem)
    {
        using var wb = new XLWorkbook { Use1904DateSystem = use1904DateSystem };
        var ws = wb.AddWorksheet();
        for (var i = 0; i < 10; ++i)
        {
            ws.Cell(i + 1, 1).Value = i;
            ws.Cell(i + 1, 2).Value = new DateTime(9999, 12, 31).AddMonths((i - 9) * months);
        }

        AssertNumber(ws, "FORECAST.ETS(B10,A1:A10,B1:B10,1)", 9);
        AssertNumber(ws, $"FORECAST.ETS(B10+{months}*30.5,A1:A10,B1:B10,1)", 10, 0.05);
    }

    // The results are from the source of DnaCalc, because no recorded result of Excel has such a timeline.
    [TestCase("{0;7;15;23;31;40;49;58;72}", 8.076923076923077)]
    [TestCase("{0;27;56;85;114;149;184;219;273}", 31.153846153846153)]
    public void Interval_can_be_exactly_on_the_edge_of_a_bin(string times, double step)
    {
        AssertNumber($"FORECAST.ETS.STAT({{1;2;3;4;5;6;7;8;9}},{times},8)", step);
    }

    [Test]
    public void Very_short_and_very_long_intervals_do_not_change_the_step()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var time = 0.0;
        for (var i = 1; i <= 60; ++i)
        {
            ws.Cell(i, 1).Value = i;
            ws.Cell(i, 2).Value = time;
            time += i switch { 20 => 0.1, 40 => 100, _ => 10 + 0.013 * (i * 7 % 40) };
        }

        AssertNumber(ws, "FORECAST.ETS.STAT(A1:A60,B1:B60,8)", 10.25, 0.25);
    }

    [Test]
    public void First_month_of_the_calendar_starts_at_zero()
    {
        const string months = "{15;46;75;106;136;167;197;228;259;289;320;350}";
        const string values = "{3;1;4;1;5;9;2;6;5;3;5;8}";

        // Day 5 is a third of the period from 0 to 15.
        AssertNumber($"FORECAST.ETS(5,{values},{months},0)-(5/3*FORECAST.ETS(15,{values},{months},0)-2/3*FORECAST.ETS(46,{values},{months},0))", 0);
    }

    [Test]
    public void Blank_cells_and_texts_are_missing_points()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        for (var row = 1; row <= 10; ++row)
        {
            ws.Cell(row, 1).Value = row * row % 7;
            ws.Cell(row, 2).Value = row;
        }

        ws.Cell("A4").Value = Blank.Value;
        ws.Cell("A8").Value = "text";
        ws.Cell("B12").Value = "text";
        ws.Cell("A13").Value = 5;

        // The time of a blank cell is known, so a completion with zeros also gives zero for it.
        var values = "{1;4;2;4;1;0;4;2}";
        var times = "{1;2;3;5;6;7;9;10}";
        AssertNumber(ws, $"FORECAST.ETS(12,A1:A14,B1:B14)-FORECAST.ETS(12,{values},{times})", 0);
        AssertNumber(ws, $"FORECAST.ETS(12,A:A,B:B)-FORECAST.ETS(12,{values},{times})", 0);
        AssertNumber(ws, $"FORECAST.ETS(12,A1:A14,B1:B14,,0)-FORECAST.ETS(12,{values},{times},,0)", 0);
    }

    [Test]
    public void Row_is_the_same_as_a_column()
    {
        AssertNumber($"FORECAST.ETS(7,{{3,1,4,1,5,9}},{Line})-FORECAST.ETS(7,{Values},{Line})", 0);
    }

    [Test]
    public void Target_can_be_an_array()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").SetDynamicFormulaA1($"FORECAST.ETS({{7;8}},{Values},{Line})");

        Assert.That((double)ws.Cell("A1").Value, Is.EqualTo(8.845371484715333).Within(1e-12));
        Assert.That((double)ws.Cell("A2").Value, Is.EqualTo(10.16470092894023).Within(1e-12));
    }

    [TestCase(1, 28, 31)]
    [TestCase(3, 90, 92)]
    [TestCase(6, 181, 184)]
    [TestCase(12, 365, 366)]
    public void Step_of_dates_can_be_a_number_of_months(int months, int shortest, int longest)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var start = new DateTime(2019, 1, 15);
        for (var i = 0; i < 20; ++i)
        {
            ws.Cell(i + 1, 1).Value = 100 + 10 * i;
            ws.Cell(i + 1, 2).Value = start.AddMonths(i * months);
        }

        // One point is missing. The values are on a line, so a forecast on a date is exact only with a step of months.
        ws.Row(8).Clear();
        ws.Cell("D1").Value = start.AddMonths(23 * months);

        AssertNumber(ws, "FORECAST.ETS(D1,A1:A20,B1:B20,0)", 330);
        Assert.That((double)ws.Evaluate("FORECAST.ETS.STAT(A1:A20,B1:B20,8)"), Is.InRange(shortest, longest));
    }

    // The first two values have almost the same time, so the longest interval is much longer than the shortest one.
    [TestCase("{0;0.001;1.01;2;3.02;4;5.01;6;7}", 1)]
    [TestCase("{0;0.0001;100;201;303;403;502;601;702}", 100)]
    public void Two_almost_equal_times_do_not_change_the_step(string times, double step)
    {
        AssertNumber($"FORECAST.ETS.STAT({{1;2;3;4;5;6;7;8;9}},{times},8)", step, step * 0.02);
    }

    [Test]
    public void Season_of_a_periodic_series_is_the_period()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        double[] week = [5, 1, 0, 2, 3, 8, 9];
        for (var i = 0; i < 42; ++i)
        {
            ws.Cell(i + 1, 1).Value = i + 10 * week[i % 7];
            ws.Cell(i + 1, 2).Value = new DateTime(2026, 1, 1).AddDays(i);
        }

        AssertNumber(ws, "FORECAST.ETS.SEASONALITY(A1:A42,B1:B42)", 7);
        AssertNumber(ws, "FORECAST.ETS(DATE(2026,2,12),A1:A42,B1:B42)", 42 + 50, 0.5);
        AssertNumber(ws, "FORECAST.ETS(DATE(2026,2,12),A1:A42,B1:B42)-FORECAST.ETS(DATE(2026,2,12),A1:A42,B1:B42,7)", 0);
        AssertNumber(ws, "FORECAST.ETS.SEASONALITY(B1:B42,B1:B42)", 0);
    }

    [Test]
    public void Season_that_is_too_long_for_the_series_has_no_effect()
    {
        AssertNumber($"FORECAST.ETS(7,{Values},{Line},4)-FORECAST.ETS(7,{Values},{Line},0)", 0);
        Assert.AreNotEqual(XLWorkbook.EvaluateExpr($"FORECAST.ETS(7,{Values},{Line},0)"), XLWorkbook.EvaluateExpr($"FORECAST.ETS(7,{Values},{Line},3)"));
    }

    [Test]
    public void Very_small_forecast_is_zero()
    {
        // The calculation of these forecasts has a rounding error, so the result without the rule is not exactly 0.
        Assert.AreEqual(0, XLWorkbook.EvaluateExpr("FORECAST.ETS(5,{-0.4;-0.3;-0.2;-0.1},{1;2;3;4},0)"));
        Assert.AreEqual(0, XLWorkbook.EvaluateExpr("FORECAST.ETS(7,{-0.7;-0.6;-0.5;-0.4;-0.3},{0;1;2;3;4},0)"));

        // The forecast is not small compared with the values.
        AssertNumber("FORECAST.ETS(6,{-0.4;-0.3;-0.2;-0.1}/1000000000,{1;2;3;4},0)*1000000000", 0.1);
    }

    [TestCase("SIN(SEQUENCE(1048576)/7)")]
    [TestCase("MOD(SEQUENCE(1048576),8784)")]
    public void Series_with_the_largest_number_of_points_needs_less_than_a_minute(string values)
    {
        var watch = Stopwatch.StartNew();
        Assert.IsTrue(XLWorkbook.EvaluateExpr($"FORECAST.ETS(1048580,{values},SEQUENCE(1048576))").IsNumber);
        Assert.That(watch.Elapsed, Is.LessThan(TimeSpan.FromMinutes(1)));
    }

    [Test]
    public void Series_with_more_points_than_a_column_is_an_error()
    {
        var watch = Stopwatch.StartNew();
        using var wb = new XLWorkbook();
        Assert.AreEqual(XLError.NumberInvalid, wb.AddWorksheet().Evaluate("FORECAST.ETS.SEASONALITY(A:XFD,A:XFD)"));
        Assert.That(watch.Elapsed, Is.LessThan(TimeSpan.FromSeconds(20)));
    }

    [Test]
    public void Cancellation_stops_the_calculation()
    {
        using var cts = new CancellationTokenSource();
        using var wb = new XLWorkbook(new LoadOptions { CancellationToken = cts.Token });
        wb.AddWorksheet().Range("A1:A200").FormulaA1 = "FORECAST.ETS(1048580,SIN(SEQUENCE(1048576)/7),SEQUENCE(1048576),ROW())";
        cts.CancelAfter(TimeSpan.FromMilliseconds(500));
        var watch = Stopwatch.StartNew();
        Assert.Throws<OperationCanceledException>(() => wb.RecalculateAllFormulas(new List<IXLCell>()));
        Assert.That(watch.Elapsed, Is.LessThan(TimeSpan.FromSeconds(20)));
    }

    private static void AssertNumber(string formula, double expected, double tolerance = 1e-11)
    {
        using var wb = new XLWorkbook();
        AssertNumber(wb.AddWorksheet(), formula, expected, tolerance);
    }

    private static void AssertNumber(IXLWorksheet ws, string formula, double expected, double tolerance = 1e-11)
    {
        var value = ws.Evaluate(formula);
        Assert.IsTrue(value.IsNumber, $"{formula}: {value}");
        Assert.That(value.GetNumber(), Is.EqualTo(expected).Within(tolerance), formula);
    }
}
