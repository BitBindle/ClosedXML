using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// The values of a timeline with one value for each step.
/// </summary>
internal sealed class TimeSeries
{
    private readonly double _last;
    private readonly CalendarPeriod? _period;

    private TimeSeries(double[] values, double first, double last, double step, CalendarPeriod? period)
    {
        Values = values;
        First = first;
        Step = step;
        _last = last;
        _period = period;
    }

    internal double[] Values { get; }

    /// <summary>
    /// The first time.
    /// </summary>
    internal double First { get; }

    /// <summary>
    /// The usual interval of the timeline.
    /// </summary>
    internal double Step { get; }

    /// <summary>
    /// Is the step a number of months or years?
    /// </summary>
    internal bool IsCalendar => _period is not null;

    /// <summary>
    /// Sort the points, find the step and add the missing points.
    /// </summary>
    /// <param name="ctx">The context of the formula.</param>
    /// <param name="points">The points in any order. The method sorts them.</param>
    /// <param name="interpolates">Is a missing value on the line between its neighbors? Else it is 0.</param>
    /// <param name="aggregation">How to use more than one value for the same step.</param>
    internal static OneOf<TimeSeries, XLError> Create(CalcContext ctx, List<(double Time, double Value)> points, bool interpolates, Aggregation aggregation)
    {
        if (points.Count < 2)
            return XLError.DivisionByZero;

        TimePointSort.Sort(CollectionsMarshal.AsSpan(points), ctx.CancellationToken);
        var times = GetDistinctTimes(ctx, points);
        if (times.Length < 2)
            return XLError.NumberInvalid;

        var intervals = ctx.AllocateArray<double>(times.Length - 1);
        for (var i = 0; i < intervals.Length; ++i)
            intervals[i] = times[i + 1] - times[i];

        if (TimelineStep.Find(intervals) is not { } step)
            return XLError.NumberInvalid;

        var farCount = intervals.Count(interval => TimelineGrid.IsFar(interval, step.Length));
        if (farCount > 0)
        {
            if (farCount >= intervals.Length - farCount)
                return XLError.NumberInvalid;

            // A time can be so large that a step before it is the same number. Excel has a number as the result of some of these timelines,
            // but the rule is not known.
            for (var i = 0; i < intervals.Length && farCount > 1; ++i)
            {
                if (TimelineGrid.IsFar(intervals[i], step.Length) && times[i + 1] - step.Length == times[i + 1])
                    return XLError.DivisionByZero;
            }

            // The other intervals decide the positions.
            step = new TimelineStep(step.Length, true);
        }

        var period = CalendarPeriod.Find(ctx, step, times, intervals);
        ctx.ThrowIfCancelled();
        if (TimelineGrid.Create(ctx, times, step, period) is not { } grid)
            return XLError.NumberInvalid;

        var positions = grid.Positions;
        var count = positions[^1] + 1;
        var last = times[grid.Last];

        // Excel counts the steps back from the last time. A large interval is only one step.
        var first = farCount > 0 ? last - (count - 1) * step.Length : times[0];

        // The last time is so large that the difference is lost in its digits.
        if (first == last && farCount == 1)
            return XLError.DivisionByZero;

        // Excel accepts 30% missing points.
        var found = 1;
        for (var i = 1; i < positions.Length; ++i)
        {
            if (positions[i] != positions[i - 1])
                found++;
        }

        if (found < 2 || count - found > count * 3L / 10)
            return XLError.NumberInvalid;

        var values = GetValues(ctx, points, times, grid, step.Length, interpolates, aggregation);
        return new TimeSeries(values, first, last, step.Length, period);
    }

    /// <summary>
    /// Get the number of steps from the last point to the target.
    /// </summary>
    internal double GetSteps(CalcContext ctx, double target)
    {
        // A negative time is not a date. Excel has a date up to the year 9999, which is near the time 3E+6.
        return _period is { } period && target is >= 0 and <= 3e6 ? period.GetCount(ctx, _last, target) : (target - _last) / Step;
    }

    private static double[] GetDistinctTimes(CalcContext ctx, List<(double Time, double Value)> points)
    {
        var count = 1;
        for (var i = 1; i < points.Count; ++i)
        {
            if (points[i].Time != points[i - 1].Time)
                count++;
        }

        var times = ctx.AllocateArray<double>(count);
        times[0] = points[0].Time;
        var last = 0;
        foreach (var (time, _) in points)
        {
            if (time != times[last])
                times[++last] = time;
        }

        return times;
    }

    /// <summary>
    /// Get one value for each position. The time of a mark sets the position of a missing point on the line between its neighbors.
    /// </summary>
    private static double[] GetValues(CalcContext ctx, List<(double Time, double Value)> points, double[] times, TimelineGrid grid, double step, bool interpolates, Aggregation aggregation)
    {
        var (positions, marks) = (grid.Positions, grid.Marks);
        var values = ctx.AllocateArray<double>(positions[^1] + 1);
        var group = new List<double>();
        var next = 0;
        var before = 0;
        for (var i = 0; i < times.Length; ++i)
        {
            for (; next < points.Count && points[next].Time == times[i]; ++next)
                group.Add(points[next].Value);

            var position = positions[i];
            if (i + 1 < times.Length && positions[i + 1] == position)
                continue;

            values[position] = Aggregate(group, aggregation);
            group.Clear();
        }

        for (var i = 1; interpolates && i < times.Length; ++i)
        {
            var count = positions[i] - positions[before];
            if (count == 0)
                continue;

            var (from, to, length) = marks is null ? (0, count, 1) : (marks[before], marks[i], step);
            var start = values[positions[before]];
            var change = RegisterMath.Subtract(values[positions[i]], start);
            var span = RegisterMath.Subtract(to, from);
            var time = to;
            for (var position = positions[i] - 1; position > positions[before]; --position)
            {
                time = RegisterMath.Subtract(time, length);
                var part = RegisterMath.Multiply(change, RegisterMath.Subtract(time, from));
                values[position] = RegisterMath.Add(start, RegisterMath.Divide(part, span));
            }

            before = i;
        }

        return values;
    }

    private static double Aggregate(List<double> values, Aggregation aggregation)
    {
        switch (aggregation)
        {
            case Aggregation.Count or Aggregation.CountA:
                return values.Count;
            case Aggregation.Max:
                return values.Max();
            case Aggregation.Median:
                values.Sort();
                return ToZeroIfTooLarge(values[(values.Count - 1) / 2] + values[values.Count / 2]) / 2;
            case Aggregation.Min:
                return values.Min();
            case Aggregation.Sum:
                return GetSum(values);
            default:
                return GetSum(values) / values.Count;
        }

        // Excel adds the last value first.
        static double GetSum(List<double> values)
        {
            var sum = 0d;
            for (var i = values.Count - 1; i >= 0; --i)
                sum += values[i];

            return ToZeroIfTooLarge(sum);
        }
    }

    /// <summary>
    /// Excel continues with 0 if a value is too large for a <see cref="double"/>.
    /// </summary>
    internal static double ToZeroIfTooLarge(double value) => double.IsFinite(value) ? value : 0;
}

/// <summary>
/// How a series uses more than one value for the same step. The numbers are the values of the argument.
/// </summary>
internal enum Aggregation
{
    Average = 1,
    Count = 2,
    CountA = 3,
    Max = 4,
    Median = 5,
    Min = 6,
    Sum = 7
}
