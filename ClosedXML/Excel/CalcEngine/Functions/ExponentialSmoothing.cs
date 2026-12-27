using System;
using System.Collections.Generic;
using System.Linq;
using static ClosedXML.Excel.CalcEngine.Functions.SignatureAdapter;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// The <c>FORECAST.ETS</c> functions. They continue a timeline with exponential smoothing.
/// </summary>
/// <remarks>
/// Microsoft documents the arguments, but not the calculation. The rules for the results are from the project DnaCalc, see
/// <c>THIRD-PARTY-NOTICES.md</c>. DnaCalc found them with recorded results of Excel.
/// </remarks>
internal static class ExponentialSmoothing
{
    private const FunctionFlags Flags = FunctionFlags.Range | FunctionFlags.ArrayParameters | FunctionFlags.Future | FunctionFlags.KeepsSingleValue;

    private const double DefaultConfidence = 0.95;

    /// <summary>
    /// The longest season that Excel accepts. It is the number of hours in a leap year.
    /// </summary>
    private const int MaxSeasonality = 8784;

    /// <summary>
    /// Two times are equal if their difference is less than this part of a step.
    /// </summary>
    private const double Tolerance = 0.001;

    /// <summary>
    /// The largest number of points. It is one full column, and it limits the time of the calculation.
    /// </summary>
    private const int MaxPoints = XLHelper.MaxRowNumber;

    public static void Register(FunctionRegistry ce)
    {
        ce.RegisterFunction("FORECAST.ETS", 3, 6, WithDefaults(Forecast, 3, 1, 1, 1), Flags, AllowRange.Only, 1, 2); // Returns a future value with exponential smoothing
        ce.RegisterFunction("FORECAST.ETS.CONFINT", 3, 7, WithDefaults(ConfidenceInterval, 3, DefaultConfidence, 1, 1, 1), Flags, AllowRange.Only, 1, 2); // Returns a confidence interval for a forecast
        ce.RegisterFunction("FORECAST.ETS.SEASONALITY", 2, 4, WithDefaults(Seasonality, 2, 1, 1), Flags, AllowRange.Only, 0, 1); // Returns the length of the season that a forecast uses
        ce.RegisterFunction("FORECAST.ETS.STAT", 3, 6, WithDefaults(Statistic, 3, 1, 1, 1), Flags, AllowRange.Only, 0, 1); // Returns a statistic of a forecast
    }

    private static AnyValue Forecast(CalcContext ctx, Span<AnyValue> args)
    {
        if (!ToNumber(args[0], ctx).TryPickT0(out var target, out var error))
            return error;

        if (!Arguments.Create(ctx, args[1], args[2], args[3..], false).TryPickT0(out var arguments, out error))
            return error;

        if (!arguments.GetSeries(ctx).TryPickT0(out var series, out error))
            return error;

        // A target can be less than one step before the first time. In a calendar, all dates before 1900 have the time 0. Thus
        // the target 0 can be one step before a first time of 0.
        var steps = series.GetSteps(ctx, target);
        var stepsBefore = 1 - series.Values.Length - steps;
        var isBefore = series.IsCalendar ? stepsBefore >= 1 : target < series.First && stepsBefore > 1 - Tolerance;
        if (steps > int.MaxValue || isBefore)
            return XLError.NumberInvalid;

        steps = Snap(series, steps);
        var model = arguments.GetModel(ctx, series);

        // Between two points the forecast is on a line. Before the last point, Excel continues the line of the next two points.
        var start = Math.Truncate(steps);
        var result = model.GetForecast(start);
        if (steps != start)
            result = RegisterMath.Add(result, RegisterMath.Multiply(RegisterMath.Subtract(model.GetForecast(start + 1), result), steps - start));

        // Such a small value is a rounding error.
        if (Math.Abs(result) < 3e-7 && Math.Abs(result) * 1000 < series.Values.Max(Math.Abs))
            return 0;

        return result;
    }

    private static AnyValue ConfidenceInterval(CalcContext ctx, Span<AnyValue> args)
    {
        if (!ToNumber(args[0], ctx).TryPickT0(out var target, out var error))
            return error;

        if (!Arguments.Create(ctx, args[1], args[2], args[3..], true).TryPickT0(out var arguments, out error))
            return error;

        var confidence = arguments.Option;
        if (confidence is < 0 or >= 1)
            return XLError.NumberInvalid;

        if (!arguments.GetSeries(ctx).TryPickT0(out var series, out error))
            return error;

        var steps = series.GetSteps(ctx, target);
        if (target < series.First || steps > int.MaxValue)
            return XLError.NumberInvalid;

        steps = Snap(series, steps);
        if (steps <= -1 || steps == 0)
            return XLError.NumberInvalid;

        // The last interval of the timeline has known points on the two sides.
        if (steps < 0)
            return 0;

        var model = arguments.GetModel(ctx, series);
        var start = Math.Floor(steps);
        var variance = model.GetVariance(start);
        if (steps != start)
            variance += (model.GetVariance(start + 1) - variance) * (steps - start);

        // The quantile of 1 is infinite. Excel uses 1 for it.
        var probability = RegisterMath.Subtract(1, RegisterMath.Subtract(1, confidence) / 2);
        var quantile = probability == 1 ? 1 : NormalDistribution.Inverse(probability);
        return RegisterMath.Multiply(quantile, RegisterMath.Sqrt(variance));
    }

    private static AnyValue Seasonality(CalcContext ctx, Span<AnyValue> args)
    {
        if (!Arguments.Create(ctx, args[0], args[1], [1, .. args[2..]], false).TryPickT0(out var arguments, out var error))
            return error;

        if (!arguments.GetSeries(ctx).TryPickT0(out var series, out error))
            return error;

        var period = arguments.GetPeriod(ctx, series);
        return period == 1 ? 0 : period;
    }

    private static AnyValue Statistic(CalcContext ctx, Span<AnyValue> args)
    {
        if (!Arguments.Create(ctx, args[0], args[1], args[2..], true).TryPickT0(out var arguments, out var error))
            return error;

        var type = arguments.Option;
        if (type is < 1 or > 8 || type != Math.Floor(type))
            return XLError.NumberInvalid;

        if (!arguments.GetSeries(ctx).TryPickT0(out var series, out error))
            return error;

        return type == 8 ? series.Step : arguments.GetModel(ctx, series).GetStatistic((int)type);
    }

    /// <summary>
    /// Use a point if the target is very near to it.
    /// </summary>
    private static double Snap(TimeSeries series, double steps)
    {
        var nearest = Math.Round(steps);
        return !series.IsCalendar && Math.Abs(steps - nearest) <= Tolerance ? nearest : steps;
    }

    /// <summary>
    /// The arguments that all functions have.
    /// </summary>
    /// <param name="Values">The known values.</param>
    /// <param name="Timeline">The times of the values.</param>
    /// <param name="Option">The confidence or the type of the statistic. The other functions have no such argument.</param>
    /// <param name="Seasonality">The number of points of a season, 0 for no season, or 1 to find the season.</param>
    /// <param name="Interpolates">Is a missing value between its neighbors? Else it is 0.</param>
    /// <param name="Aggregation">How to use more than one value for the same time.</param>
    private readonly record struct Arguments(AnyValue Values, AnyValue Timeline, double Option, int Seasonality, bool Interpolates, Aggregation Aggregation)
    {
        /// <summary>
        /// Read the arguments. Excel reads the numbers before it compares the sizes, and it tests their limits after that.
        /// </summary>
        internal static OneOf<Arguments, XLError> Create(CalcContext ctx, AnyValue values, AnyValue timeline, Span<AnyValue> options, bool hasOption)
        {
            // An error in a cell has a lower priority than the other arguments.
            if (values.IsBlank || timeline.IsBlank)
                return XLError.IncompatibleValue;

            if (values.TryPickError(out var error) || timeline.TryPickError(out error))
                return error;

            // The confidence and the three common options. These values apply if the formula has fewer arguments.
            Span<double> numbers = [DefaultConfidence, 1, 1, 1];
            for (var i = 0; i < options.Length; ++i)
            {
                if (!ToNumber(options[i], ctx).TryPickT0(out numbers[hasOption ? i : i + 1], out error))
                    return error;
            }

            if (CalcContext.GetItemCount(values) != CalcContext.GetItemCount(timeline))
                return XLError.NoValueAvailable;

            var (seasonality, completion, aggregation) = (numbers[1], numbers[2], numbers[3]);
            if (seasonality is < 0 or > MaxSeasonality || seasonality != Math.Floor(seasonality) ||
                completion is not (0 or 1) ||
                aggregation is < 1 or > 7 || aggregation != Math.Floor(aggregation))
                return XLError.NumberInvalid;

            return new Arguments(values, timeline, numbers[0], (int)seasonality, completion == 1, (Aggregation)aggregation);
        }

        /// <summary>
        /// Read the points. A point without a number for the time or for the value does not count.
        /// </summary>
        internal OneOf<TimeSeries, XLError> GetSeries(CalcContext ctx)
        {
            var count = CalcContext.GetItemCount(Values);
            if (count == 1)
                return XLError.DivisionByZero;

            if (count > MaxPoints)
                return XLError.NumberInvalid;

            var points = new List<(double, double)>();
            foreach (var (value, time) in ctx.GetAllValues(Values).Zip(ctx.GetAllValues(Timeline)))
            {
                ctx.ThrowIfCancelled();
                if (value.TryPickError(out var error) || time.TryPickError(out error))
                    return error;

                if (!time.TryPickNumber(out var timeNumber))
                    continue;

                if (value.TryPickNumber(out var number))
                    points.Add((timeNumber, number));
                else if (value.IsBlank && !Interpolates)
                    points.Add((timeNumber, 0));
                else if (!value.IsBlank && Aggregation == Aggregation.CountA)
                    points.Add((timeNumber, 1));
            }

            return TimeSeries.Create(ctx, points, Interpolates, Aggregation);
        }

        /// <summary>
        /// Get the number of points of a season, or 1 for no season.
        /// </summary>
        internal int GetPeriod(CalcContext ctx, TimeSeries series)
        {
            // Excel ignores a season that is too long for the number of points.
            var count = series.Values.Length;
            return Seasonality switch
            {
                0 => 1,
                1 => SeasonDetector.GetPeriod(ctx, series.Values),
                _ => count > 4 && 7L * count >= 10L * (Seasonality + 1) ? Seasonality : 1,
            };
        }

        internal SmoothingModel GetModel(CalcContext ctx, TimeSeries series) => SmoothingModel.Fit(ctx, series.Values, GetPeriod(ctx, series));
    }
}
