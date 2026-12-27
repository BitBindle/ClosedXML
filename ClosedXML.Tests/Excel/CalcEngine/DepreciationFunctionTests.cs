using System;
using System.Linq;
using System.Threading;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

/// <summary>
/// Tests of <c>AMORDEGRC</c>, <c>AMORLINC</c> and <c>VDB</c>.
/// </summary>
[TestFixture]
[Issue("20")]
public class DepreciationFunctionTests
{
    [TestCase("AMORDEGRC(2400,39679,39813,300,1,0.15,1)", 776, 0)]
    [TestCase("AMORLINC(2400,39679,39813,300,1,0.15,1)", 360, 0)]
    [TestCase("VDB(2400,300,3650,0,1)", 1.32, 5e-3)]
    [TestCase("VDB(2400,300,120,0,1)", 40, 1e-10)]
    [TestCase("VDB(2400,300,10,0,1)", 480, 1e-10)]
    [TestCase("VDB(2400,300,120,6,18)", 396.31, 5e-3)]
    [TestCase("VDB(2400,300,120,6,18,1.5)", 311.81, 5e-3)]
    [TestCase("VDB(2400,300,10,0,0.875,1.5)", 315, 1e-10)]
    public void Functions_give_the_results_of_the_Microsoft_documentation(string formula, double expected, double tolerance)
    {
        Assert.AreEqual(expected, Evaluate(formula), tolerance);
    }

    // The expected values are results of Excel.
    [TestCase("AMORDEGRC(200,DATE(1977,5,4),DATE(2002,5,14),50,1.7,0.07,3)", 9)]
    [TestCase("AMORDEGRC(200,DATE(1998,2,28),DATE(2003,3,31),10,1.7,0.07,4)", 4)]
    [TestCase("AMORDEGRC(100,DATE(1977,5,4),DATE(2000,2,29),0,0,0.15,0)", 100)]
    [TestCase("AMORDEGRC(100,DATE(1992,11,30),DATE(2000,2,29),10,0,0.07,1)", 90)]
    [TestCase("AMORDEGRC(100,DATE(1998,2,28),DATE(2003,3,31),10,1.7,0.3,4)", 5)]
    [TestCase("AMORDEGRC(200,DATE(1992,11,30),DATE(2003,3,31),10,1.7,0.15,4)", 4)]
    [TestCase("AMORDEGRC(200,DATE(1977,5,4),DATE(2003,3,31),50,1.7,0.3,1)", 23)]
    [TestCase("AMORDEGRC(100,DATE(1977,5,4),DATE(1979,5,4),10,1,0.3,3)", 5)]
    [TestCase("AMORDEGRC(100,DATE(1998,2,28),DATE(1999,2,28),10,2,0.3,1)", 15)]
    [TestCase("AMORDEGRC(200,DATE(2001,3,31),DATE(2003,3,31),0,2,0.3,3)", 6)]
    [TestCase("AMORDEGRC(100,DATE(1997,2,28),DATE(1999,2,28),50,1.7,0.3,4)", 23)]
    [TestCase("AMORDEGRC(100,DATE(1997,2,28),DATE(1999,2,28),10,1.7,0.1,0)", 13)]
    [TestCase("AMORDEGRC(100,DATE(1998,2,28),DATE(2002,5,14),50,1,0.1,3)", 13)]
    [TestCase("AMORDEGRC(100,DATE(2007,6,30),DATE(2009,6,30),10,1,0.07,3)", 11)]
    [TestCase("AMORDEGRC(100,DATE(2001,3,31),DATE(2002,5,14),50,1.7,0.3,0)", 23)]
    [TestCase("AMORDEGRC(100,DATE(1998,2,28),DATE(2009,6,30),0,0,0.15,3)", 100)]
    [TestCase("AMORLINC(200,DATE(1997,2,28),DATE(1999,2,28),50,1,0.1,3)", 20)]
    [TestCase("AMORLINC(100,DATE(2001,3,31),DATE(2009,6,30),0,0.3,0.1,3)", 10)]
    [TestCase("AMORLINC(200,DATE(1997,2,28),DATE(2000,2,29),10,0.3,0.1,3)", 20)]
    [TestCase("AMORLINC(200,DATE(1977,5,4),DATE(1999,2,28),10,0,0.07,1)", 190)]
    [TestCase("AMORLINC(100,DATE(1992,11,30),DATE(2002,5,14),0,1,0.1,3)", 5.424657534247)]
    [TestCase("AMORLINC(200,DATE(1992,11,30),DATE(2000,2,29),50,1.7,0.07,3)", 14)]
    [TestCase("AMORLINC(100,DATE(1977,5,4),DATE(1979,5,4),50,2,0.07,4)", 7)]
    [TestCase("AMORLINC(200,DATE(2007,6,30),DATE(2009,6,30),10,1.7,0.07,1)", 14)]
    [TestCase("AMORLINC(100,DATE(2000,5,14),DATE(2002,5,14),50,1.7,0.07,1)", 7)]
    [TestCase("AMORLINC(200,DATE(1997,2,28),DATE(2003,3,31),10,1.7,0.07,4)", 14)]
    [TestCase("VDB(200,0,12.7,1,3.3,3,TRUE)", 69.95934004268)]
    [TestCase("VDB(200,10,13,1,4.2,4.5,FALSE)", 96.74609742171)]
    [TestCase("VDB(200,10,40,0,13,1,FALSE)", 62.02592905405)]
    [TestCase("VDB(100,10,13,0,1,4.5,FALSE)", 34.61538461538)]
    [TestCase("VDB(200,50,1,0,0.8,4.5,FALSE)", 120)]
    [TestCase("VDB(200,50,13,1,3.3,1,TRUE)", 30.94009313399)]
    [TestCase("VDB(100,0,12.7,1,3,4.5,FALSE)", 37.64969734664)]
    [TestCase("VDB(100,0,12.7,0,3.3,50.3,TRUE)", 100)]
    [TestCase("VDB(200,10,40,0,20,4.5,FALSE)", 181.6178108674)]
    [TestCase("VDB(100,10,13,0,1,1,FALSE)", 7.692307692308)]
    [TestCase("VDB(200,10,40,2,3.3,3,TRUE)", 16.3959140625)]
    [TestCase("VDB(100,10,12.7,0,3.3,1,FALSE)", 24.22462471093)]
    [TestCase("VDB(100,10,12.7,1,4.2,4.5,TRUE)", 48.41892648192)]
    [TestCase("VDB(100,10,12.7,2,3.3,1,FALSE)", 9.096594454871)]
    [TestCase("VDB(200,50,13,0,3,3,FALSE)", 108.9667728721)]
    [TestCase("VDB(100,10,40,0,3.3,50.3,TRUE)", 90)]
    [TestCase("AMORDEGRC(100,DATE(2014,1,1),DATE(2016,1,1),50,1,0.3,1)", 23)] // The product is a half with a rounding error.
    public void Functions_give_the_results_of_Excel(string formula, double expected)
    {
        Assert.AreEqual(expected, Evaluate(formula), 1e-10 * Math.Max(1, Math.Abs(expected)));
    }

    // The expected values are results of LibreOffice.
    [TestCase("VDB(35000,7500,36,10,20,2,1)", 8603.80245372397)]
    [TestCase("VDB(35000,7500,36,0,20,2,1)", 23841.74274636413)]
    public void Vdb_gives_the_results_of_LibreOffice(string formula, double expected)
    {
        Assert.AreEqual(expected, Evaluate(formula), 1e-10 * expected);
    }

    // The documentation has the error #NUM! for a life between 2 and 3 years and between 4 and 5 years. Excel has it only
    // for a life of 2 years or less. The result for the life 2.5 is from a report of a user of Excel, not from a workbook.
    [TestCase("0.5", null)]
    [TestCase("1/2.5", 2009)]
    [TestCase("1/3", 2507)]
    [TestCase("0.25", 2348)]
    [TestCase("1/4.5", 2475)]
    [TestCase("0.2", 2404)]
    [TestCase("1/6", 2225)]
    [TestCase("0.1", 1877)]
    public void AmorDegrc_accepts_an_asset_life_of_more_than_two_years(string rate, double? expected)
    {
        var actual = XLWorkbook.EvaluateExpr($"AMORDEGRC(10000,43831,44196,1000,1,{rate},4)");
        Assert.AreEqual(expected ?? (XLCellValue)XLError.NumberInvalid, actual);
    }

    [Test]
    public void AmorDegrc_depreciates_the_full_value_until_the_last_period()
    {
        // The rate is 50% in the period before the last one and 100% in the last one.
        var expected = new[] { 3989, 2404, 1443, 1082, 1082, 0, 0 };
        for (var period = 0; period < expected.Length; period++)
            Assert.AreEqual(expected[period], Evaluate($"AMORDEGRC(10000,43831,44196,1000,{period},0.2,4)"));
    }

    [Test]
    public void AmorDegrc_has_one_period_less_if_the_first_period_is_a_full_year()
    {
        // There are no days from the purchase to the end of the first period.
        var expected = new[] { 4000, 2400, 1800, 1800, 0 };
        for (var period = 0; period < expected.Length; period++)
            Assert.AreEqual(expected[period], Evaluate($"AMORDEGRC(10000,43831,43831,1000,{period},0.2,4)"));
    }

    // For a life of 3 years with a full first period, the period with the rate 50% would be the first one. So the rate does
    // not grow. No result of Excel is known. The formula of ExcelFinancialFunctions gives the same results.
    [TestCase("1/3", 5000, 2500, 1250, 625)]
    [TestCase("0.35", 5250, 2494, 1185, 563)]
    [TestCase("0.49", 7350, 1948, 516, 137)]
    public void AmorDegrc_keeps_the_rate_for_a_life_of_three_years_with_a_full_first_period(string rate, params double[] expected)
    {
        for (var period = 0; period <= 4; period++)
        {
            var depreciation = period < expected.Length ? expected[period] : 0;
            Assert.AreEqual(depreciation, Evaluate($"AMORDEGRC(10000,43831,43831,0,{period},{rate},4)"), $"Period {period}");
        }
    }

    // The first five pairs have 0 counted days, so the first period is a full year.
    [TestCase(0, "DATE(2023,1,30),DATE(2023,1,31)")]
    [TestCase(0, "DATE(2024,2,29),DATE(2024,2,29)")]
    [TestCase(4, "DATE(2023,1,30),DATE(2023,1,31)")]
    [TestCase(1, "DATE(2024,2,28),DATE(2024,2,29)")]
    [TestCase(3, "DATE(2024,2,28),DATE(2024,2,29)")]
    [TestCase(0, "DATE(2023,1,30),DATE(2023,7,31)")]
    [TestCase(1, "DATE(2023,1,30),DATE(2023,7,31)")]
    [TestCase(3, "DATE(2023,1,30),DATE(2023,1,31)")]
    [TestCase(4, "DATE(2023,1,1),DATE(2026,12,31)")]
    public void Sum_of_the_French_depreciation_is_not_more_than_the_cost_and_the_rounding(int basis, string dates)
    {
        using var wb = new XLWorkbook();
        const double cost = 1e9;
        foreach (var function in new[] { "AMORDEGRC", "AMORLINC" })
        {
            // Each life has its lowest rate, a rate in the middle and a rate near the next shorter life.
            foreach (var rate in Enumerable.Range(3, 32).SelectMany(life => new[] { 1.0 / life, 1 / (life - 0.5), 1 / (life - 0.999) }))
            {
                foreach (var salvage in new[] { 0, 0.1 * cost, 0.7 * cost })
                {
                    var sum = 0.0;
                    var periods = Math.Ceiling(1 / rate) + 2;
                    for (var period = 0; period <= periods; period++)
                    {
                        var formula = FormattableString.Invariant($"{function}({cost},{dates},{salvage},{period},{rate},{basis})");
                        var depreciation = (double)wb.Evaluate(formula);
                        Assert.That(depreciation, Is.GreaterThanOrEqualTo(0), formula);
                        sum += depreciation;
                    }

                    // AMORDEGRC rounds each period to a whole number, so each period can add 0.5 to the sum.
                    var limit = function == "AMORLINC" ? cost - salvage + 1e-5 : cost + periods / 2;
                    Assert.That(sum, Is.LessThanOrEqualTo(limit), FormattableString.Invariant($"{function}, rate {rate}, salvage {salvage}"));
                }
            }
        }
    }

    // US 30/360 does not have 1900-02-29, so 1900-02-28 is the end of the month.
    [TestCase("AMORDEGRC(360000,59,91,0,0,0.1,0)", 7750)]
    [TestCase("AMORLINC(100000,59,2958465,100,0,1E-07,0)", 80.99836111111111)]
    [TestCase("AMORLINC(2,59,2958465,0.5,0,1E-300)", 1.6199672222222223E-296)]
    [Issue("381")]
    public void French_depreciation_starts_at_the_end_of_February_1900(string formula, double expected)
    {
        Assert.That((double)XLWorkbook.EvaluateExpr(formula), Is.EqualTo(expected).Within(1).Ulps);
    }

    [Test]
    public void AmorLinc_depreciates_until_the_salvage_value()
    {
        // The first period has 134 of 366 days, because the year of the purchase is a leap year.
        const double first = 2400 * 0.15 * 134 / 366;
        var expected = new[] { first, 360, 360, 360, 360, 360, 2100 - first - 5 * 360, 0, 0 };
        for (var period = 0; period < expected.Length; period++)
            Assert.AreEqual(expected[period], Evaluate($"AMORLINC(2400,39679,39813,300,{period},0.15,1)"), 1e-10);
    }

    [TestCase("AMORDEGRC(1000,39679,39813,1000,1,0.15)")]
    [TestCase("AMORLINC(1000,39679,39813,1000,1,0.15)")]
    [TestCase("AMORDEGRC(2400,39679,39813,300,0.5,0.15)")]
    [TestCase("VDB(2400,300,10,10,10)")]
    [TestCase("VDB(0,0,10,0,10)")]
    public void Depreciation_can_be_zero(string formula)
    {
        Assert.AreEqual(0, XLWorkbook.EvaluateExpr(formula));
    }

    [TestCase("AMORDEGRC", ",1,0.15,2")] // The French accounting system does not have the basis 2.
    [TestCase("AMORDEGRC", ",1,0.15,5")]
    [TestCase("AMORDEGRC", ",-1,0.15,1")]
    [TestCase("AMORDEGRC", ",1,0,1")]
    [TestCase("AMORLINC", ",1,0.15,2")]
    [TestCase("AMORLINC", ",1,0.15,-1")]
    [TestCase("AMORLINC", ",-1,0.15,1")]
    [TestCase("AMORLINC", ",1,-0.15,1")]
    public void French_depreciation_has_a_number_error_for_invalid_numbers(string function, string arguments)
    {
        Assert.AreEqual(XLError.NumberInvalid, XLWorkbook.EvaluateExpr($"{function}(2400,39679,39813,300{arguments})"));
    }

    [TestCase("AMORDEGRC")]
    [TestCase("AMORLINC")]
    public void French_depreciation_checks_the_dates_and_the_values(string function)
    {
        Assert.AreEqual(XLError.NumberInvalid, XLWorkbook.EvaluateExpr($"{function}(2400,39813,39679,300,1,0.15,1)"));
        Assert.AreEqual(XLError.NumberInvalid, XLWorkbook.EvaluateExpr($"{function}(-2400,39679,39813,300,1,0.15,1)"));
        Assert.AreEqual(XLError.NumberInvalid, XLWorkbook.EvaluateExpr($"{function}(2400,39679,39813,-300,1,0.15,1)"));
        Assert.AreEqual(XLError.NumberInvalid, XLWorkbook.EvaluateExpr($"{function}(300,39679,39813,2400,1,0.15,1)"));
        Assert.AreEqual(XLError.IncompatibleValue, XLWorkbook.EvaluateExpr($"{function}(2400,-1,39813,300,1,0.15,1)"));
        Assert.AreEqual(XLError.IncompatibleValue, XLWorkbook.EvaluateExpr($"{function}(2400,39679,2958466,300,1,0.15,1)"));
        Assert.AreEqual(XLError.IncompatibleValue, XLWorkbook.EvaluateExpr($"{function}(2400,39679,39813,300,TRUE,0.15,1)"));
        Assert.AreEqual(XLError.IncompatibleValue, XLWorkbook.EvaluateExpr($"{function}(2400,\"text\",39813,300,1,0.15,1)"));
        Assert.AreEqual(XLError.DivisionByZero, XLWorkbook.EvaluateExpr($"{function}(2400,39679,39813,300,1,1/0,1)"));
    }

    [TestCase("VDB(-1,300,10,0,1)")]
    [TestCase("VDB(2400,-1,10,0,1)")]
    [TestCase("VDB(2400,300,0,0,1)")]
    [TestCase("VDB(2400,300,10,-1,1)")]
    [TestCase("VDB(2400,300,10,2,1)")]
    [TestCase("VDB(2400,300,10,0,11)")]
    [TestCase("VDB(2400,300,10,0,1,-1)")]
    public void Vdb_has_a_number_error_for_invalid_numbers(string formula)
    {
        Assert.AreEqual(XLError.NumberInvalid, XLWorkbook.EvaluateExpr(formula));
    }

    [TestCase("VDB(2400,300,10,0,TRUE)", "VDB(2400,300,10,0,1)")]
    [TestCase("VDB(\"2400\",300,10,0,1)", "VDB(2400,300,10,0,1)")]
    [TestCase("VDB(2400,D5,10,0,10)", "VDB(2400,0,10,0,10)")] // A blank cell is 0.
    [TestCase("VDB(35000,7500,36,10,20,2,\"TRUE\")", "VDB(35000,7500,36,10,20,2,TRUE)")]
    [TestCase("VDB(35000,7500,36,10,20,2,-1)", "VDB(35000,7500,36,10,20,2,TRUE)")]
    [TestCase("VDB(35000,7500,36,10,20,2,)", "VDB(35000,7500,36,10,20)")]
    public void Vdb_converts_its_arguments(string formula, string sameFormula)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        Assert.AreEqual(ws.Evaluate(sameFormula), ws.Evaluate(formula));
    }

    [TestCase("VDB(2400,\"text\",10,0,1)", XLError.IncompatibleValue)]
    [TestCase("VDB(2400,300,10,0,1,2,\"text\")", XLError.IncompatibleValue)]
    [TestCase("VDB(2400,300,10,#N/A,1)", XLError.NoValueAvailable)]
    [TestCase("VDB(2400,300,10,0,1,2,#N/A)", XLError.NoValueAvailable)]
    public void Vdb_keeps_the_error_of_an_argument(string formula, XLError expected)
    {
        Assert.AreEqual(expected, XLWorkbook.EvaluateExpr(formula));
    }

    // A start in the middle of a period starts a new sequence of periods. So Excel gives less for 0.5 to 1 than the
    // difference of 0 to 1 and 0 to 0.5.
    [Test]
    public void Vdb_starts_the_periods_at_the_start_period()
    {
        Assert.AreEqual(0.1479, Evaluate("VDB(100,10,13,0,1,1)-VDB(100,10,13,0,0.5,1)-VDB(100,10,13,0.5,1,1)"), 5e-5);
        Assert.AreEqual(0, Evaluate("VDB(100,10,13,0,1,1,TRUE)-VDB(100,10,13,0,0.5,1,TRUE)-VDB(100,10,13,0.5,1,1,TRUE)"), 1e-12);
    }

    // Compare the function with a loop in simple arithmetic. The last period can be shorter than the other ones. If the
    // declining balance takes all of the available value, a short period has only a part of it. The recorded result for
    // VDB(1000,100,2.5,1.5,2,2,0) shows this rule.
    [Test]
    public void Vdb_is_the_sum_of_the_periods([Values(0, 300, 2000)] double salvage, [Values(1, 5, 12.7, 60)] double life, [Values(0.5, 1, 2, 7.5)] double factor, [Values] bool noSwitch)
    {
        using var wb = new XLWorkbook();
        const double cost = 2400;
        var value = cost;
        var sum = 0.0;
        var isStraightLine = false;
        for (var period = 0; period < life; period++)
        {
            var part = Math.Min(1, life - period);
            var available = value - salvage;
            var declining = Math.Min(value * Math.Min(factor / life, 1), available);
            isStraightLine |= !noSwitch && declining < available && available / (life - period) > declining;
            var depreciation = isStraightLine ? available / (life - period) : declining;
            foreach (var end in new[] { 0.3 * part, part })
            {
                var formula = FormattableString.Invariant($"VDB({cost},{salvage},{life},{period},{period + end},{factor},{noSwitch})");
                Assert.AreEqual(depreciation * end, (double)wb.Evaluate(formula), 1e-9, formula);
            }

            value -= depreciation;
            sum += depreciation * part;
        }

        var totalFormula = FormattableString.Invariant($"VDB({cost},{salvage},{life},0,{life},{factor},{noSwitch})");
        var total = (double)wb.Evaluate(totalFormula);
        Assert.AreEqual(sum, total, 1e-9, totalFormula);
        Assert.That(total, Is.InRange(0, cost - salvage + 1e-9), totalFormula);
        if (!noSwitch && life == Math.Floor(life))
            Assert.AreEqual(cost - salvage, total, 1e-9, totalFormula);
    }

    [TestCase("VDB(2400,300,1E9,0,1E9)", 2100)]
    [TestCase("VDB(2400,300,1E9,0,1E9,2,TRUE)", 2075.1953208)]
    [TestCase("VDB(2400,300,1000000,0,1000000)", 2100)]
    [TestCase("VDB(2400,300,1E300,0,1E300)", 2100)]
    [TestCase("VDB(2400,300,1E-300,0,1E-300)", 2100)]
    [TestCase("VDB(2400,300,10,0,10,1E300)", 2100)]
    [TestCase("VDB(1E308,0,10,0,10,10)", 1e308)]
    [TestCase("AMORLINC(2400,39679,39813,300,1E9,1E-12,1)", 2.4e-9)]
    [TestCase("AMORDEGRC(2400,39679,39813,300,1E9,1E-12,1)", 0)]
    [TestCase("AMORDEGRC(2400,39679,39813,300,1E300,3E-308,1)", 0)]
    [TestCase("AMORDEGRC(10000,40000,40180,500,1E20,1E-30,0)", 0)]
    [TestCase("AMORDEGRC(2400,39679,39813,300,1E22,1E-24,1)", 0)]
    [TestCase("AMORLINC(2400,39679,39813,300,1E300,3E-308,1)", 7.2E-305)]
    [TestCase("AMORDEGRC(1E15,40000,40000,0,1E9,1E-10,0)", 194700)] // 1E15*2.5E-10*EXP(-0.25)
    [CancelAfter(30_000)]
    public void Depreciation_of_many_periods_has_no_long_loop(string formula, double expected, CancellationToken token)
    {
        using var wb = new XLWorkbook(new LoadOptions { CancellationToken = token });
        var cell = wb.AddWorksheet().Cell("A1");
        cell.FormulaA1 = formula;
        Assert.AreEqual(expected, cell.Value.GetNumber(), 1e-9 * Math.Abs(expected));
    }

    [TestCase("AMORDEGRC")]
    [TestCase("AMORLINC")]
    public void French_depreciation_of_many_periods_can_be_cancelled(string function)
    {
        using var cts = new CancellationTokenSource();
        using var wb = new XLWorkbook(new LoadOptions { CancellationToken = cts.Token });
        var cell = wb.AddWorksheet().Cell("A1");
        cell.FormulaA1 = $"{function}(1E15,40000,40000,0,1E9,1E-10,0)";
        cts.Cancel();

        Assert.Throws<OperationCanceledException>(() => _ = cell.Value);
    }

    // Excel stores each step with two roundings and calculates each period, so the last digits are different from the exact
    // result.
    [TestCase("DB", 15258.991267077634, 597679.4821917507, 88561.10906614579, 18.410473053354842, 14.825289720652208)]
    [TestCase("DB", 9069.388490300102, 925448.7382643423, 90906.04571928231, 39.72986756097512, 31.707164886570286)]
    [TestCase("DB", -1062.212896398812, 1, 2000, 10, 10, 12)]
    [TestCase("DB", 0, 1.0123638476905227E+110, 2.2250738585072014E-308, 4.494232837155791E+307, 1099511627776, 5)]
    [TestCase("DB", 249.97500000000002, 1000, 100, 0.5, 1, 6)]
    [TestCase("DB", 31.982404899884347, 1000, 100, 10, 10, 1)]
    [TestCase("DB", 18143.57537431399, 947509.2107771839, 87293.75487089473, 27.7951323081614, 18.905984170470905)]
    [TestCase("DB", 11524.573270806453, 433363.7011373258, 57941.90645539186, 49.5925208095007, 11.69100344766859)]
    [TestCase("DDB", 19372.20678405789, 784822.8885250507, 55160.86171755866, 42.26065396384049, 14.42584341679662)]
    [TestCase("DDB", 55254.6518217442, 825344.510700963, 75494.61583947377, 5.854322250409309, 4.89921909155052)]
    [TestCase("DDB", 1.3150684931506849, 2400, 300, 3650, 1)]
    [TestCase("DDB", 33911.15583728444, 800919.6068154208, 19103.106587003826, 44.22827183983364, 2.4219455362916538)]
    [TestCase("DDB", 148.7603305785124, 1000, 100, 5.5, 2, 1)]
    [TestCase("DDB", 31.51247048623047, 1000, 100, 10, 10, 0.5)]
    [TestCase("DDB", 8032.68967305104, 317941.6109756118, 57689.86173619059, 40.266983270905904, 14.26865705520638)]
    [TestCase("DDB", 5386.627841363098, 240579.24020430198, 93355.76116041809, 46.797064034390395, 15.80055592478805)]
    [TestCase("VDB", 5.06E-321, 3.928936852345455E-305, 3.9289368523454547E-305, 30.017903492764052, 0.8047512954350853, 16.97762102670297, 5.5567846027800885, 0.0)]
    [TestCase("VDB", 270664.66596053547, 819591.1676776409, 26894.9195475927, 44.76746487189905, 1.5458053515224979, 11.12303583381383)]
    [TestCase("VDB", 1.3150684931506849, 2400, 300, 3650, 0, 1)]
    [TestCase("VDB", 7963512.803667853, 759781319.4473927, 737145770.1335682, 23.619012001975033, 0.9226626757822772, 1.9226626757822773, 0.25, 0.0)]
    [TestCase("VDB", 2.3719063771796403E+32, 6.431149626194703E+48, 6.431149626194702E+48, 0.6539749739832309, 0.12044316541294076, 0.2399407560606701, 0, 0.0)]
    [TestCase("VDB", 0, 5.692855175274956E-76, 5.692855175274955E-76, 18.139390257347312, 0.49988063507845104, 15.609761043880738, 8.520080548996768, 0.0)]
    [TestCase("VDB", 107736.44491516256, 347151.4943476771, 6361.1048298422675, 36.55255359178742, 2.5413495613112924, 10.417802779514709)]
    [TestCase("VDB", 4.589214833167055E-308, 8.900295434028806E-308, 0, 2, 1, 2, 0.9687500000009095, 0.0)]
    [TestCase("VDB", 4.75832841727725E-29, 2.8609133029704347E-12, 1.0899950744808847E-11, 12.660905118953657, 8.60036630411116, 8.92612822093366, 0, 0.0)]
    [TestCase("VDB", 1.6031549839305446E+27, 7.931503209860547E+42, 2.1557242655443765E+43, 46.41951417471734, 1.2072210508866064, 30.48259415306022, 0, 0.0)]
    [TestCase("VDB", 4.31108060086175E-308, 8.900295434028806E-308, 0, 2, 0, 1, 0.9687500000009095, 0.0)]
    [TestCase("VDB", 4.589214833171103E-308, 8.900295434028806E-308, 0, 2, 1, 2, 0.9687500000000001, 0.0)]
    [TestCase("VDB", -4.291946094770253E-24, 1.4711616117938839E-24, 5.763107706564137E-24, 9.339955505233787, 0.353695700210116, 7.064162961894157, 2, 0.0)]
    [TestCase("VDB", 9045.267388737193, 140779.3326758163, 97587.24406350373, 45.45918688452008, 6.177710698343001, 40.44151606147568)]
    [Issue("381")]
    public void Depreciation_has_the_digits_of_Excel(string function, double expected, params double[] arguments)
    {
        // A number in the text of a formula can lose digits.
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(arguments);
        var cells = Enumerable.Range(1, arguments.Length).Select(row => $"A{row}");

        // A different platform can have a different last digit of a logarithm.
        Assert.That((double)ws.Evaluate($"{function}({string.Join(",", cells)})"), Is.EqualTo(expected).Within(2).Ulps);
    }

    [TestCase("DB(1.5E-307,3E-308,5,2,1)", 4.125E-308)] // The depreciation of the first month is too small for a number.
    [TestCase("DB(1,10,1/(2^32-2),0.5,12)", 0.99)] // The exponent is an integer of 32 bits.
    [TestCase("DB(1E-300,1E+10,1,1,12)", 1E-300)] // A ratio that is too large is zero.
    [TestCase("DB(1E-300,1E+10,4.4E+307,0.5,6)", 2.5E-301)]
    [TestCase("DB(1000,0,4.5E+307,0.5,6)", 0)]
    [TestCase("DDB(1000,0,1.79769313486231E+308,1.79769313486231E+308,0.9*1.79769313486231E+308)", 900)]
    [TestCase("SYD(1E-300,0,1E-300,1E-300)", 2)]
    [TestCase("VDB(0,1E-300,1,1,1,1E-5)", 0)]
    [TestCase("VDB(1000,0,10,10,10)", 0)]
    [Issue("381")]
    public void Depreciation_has_the_limits_of_the_steps_of_Excel(string formula, double expected)
    {
        Assert.AreEqual(expected, Evaluate(formula));
    }

    [TestCase("DB(1000,100,10,2,)", XLError.NumberInvalid)] // An empty last argument is 0
    [TestCase("DDB(1000,100,10,2,)", XLError.NumberInvalid)]
    [TestCase("DB(100,10,2.3E-308,1)", XLError.NumberInvalid)]
    [TestCase("DB(100,10,2^-1022/2,1)", XLError.NumberInvalid)]
    [TestCase("DB(360,1000,1E-300,0.5,1)", XLError.NumberInvalid)]
    [TestCase("DB(1E-300,1E+10,4.5E+307,0.5,6)", XLError.NumberInvalid)]
    [TestCase("VDB(10,0,0,0,0)", XLError.DivisionByZero)]
    [TestCase("VDB(10,0,0,0,1)", XLError.NumberInvalid)]
    [TestCase("VDB(0,1E-300,1,1,1,1E-10)", XLError.DivisionByZero)]
    [TestCase("VDB(1000,0,1,1,1)", XLError.DivisionByZero)]
    [TestCase("VDB(0,1E+300,1,1,1,1E+20)", XLError.DivisionByZero)]
    [TestCase("VDB(0,1E+300,2,1,1,1E+20)", XLError.NumberInvalid)]
    [TestCase("VDB(2400,300,10,0,10,1E308)", XLError.NumberInvalid)] // The depreciation of the first period is too large.
    [TestCase("VDB(1E308,0,10,0,10,1E308)", XLError.NumberInvalid)]
    [TestCase("VDB(2400,300,10,0,10,1E308,TRUE)", XLError.NumberInvalid)]
    [Issue("381")]
    public void Depreciation_has_the_errors_of_the_steps_of_Excel(string formula, XLError expected)
    {
        Assert.AreEqual(expected, XLWorkbook.EvaluateExpr(formula));
    }

    private static double Evaluate(string formula) => (double)XLWorkbook.EvaluateExpr(formula);
}
