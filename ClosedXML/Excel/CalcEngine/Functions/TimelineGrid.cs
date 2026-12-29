using System;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// The position of each time of a timeline on a grid with a constant step.
/// </summary>
/// <remarks>
/// Excel does not only round the distance from the first time. A time near its position corrects the grid for the times after it.
/// These rules are from the project DnaCalc, see <c>THIRD-PARTY-NOTICES.md</c>. DnaCalc found them with recorded results of Excel.
/// </remarks>
internal sealed class TimelineGrid
{
    /// <summary>
    /// A time corrects the grid if its distance from the position is not more than this part of a step.
    /// </summary>
    private const double Tolerance = 0.1;

    private readonly CalcContext _ctx;
    private readonly double[] _times;
    private readonly double _step;

    private TimelineGrid(CalcContext ctx, double[] times, double step)
    {
        _ctx = ctx;
        _times = times;
        _step = step;
        Positions = ctx.AllocateArray<int>(times.Length);
    }

    /// <summary>
    /// The number of steps from the first position, for each time.
    /// </summary>
    internal int[] Positions { get; }

    /// <summary>
    /// The index of the time that a forecast starts from.
    /// </summary>
    internal int Last { get; private set; }

    /// <summary>
    /// The exact time of the position of each time, or <c>null</c> if only the number of steps is important.
    /// </summary>
    internal double[]? Marks { get; private set; }

    /// <summary>
    /// Find the positions of all times.
    /// </summary>
    /// <returns><c>null</c> if the step does not fit the times.</returns>
    internal static TimelineGrid? Create(CalcContext ctx, double[] times, TimelineStep step, CalendarPeriod? period)
    {
        // Such a timeline has more than 30% missing points. The rounding of an interval removes less than half a step.
        var steps = 0d;
        for (var i = 1; i < times.Length; ++i)
        {
            var interval = times[i] - times[i - 1];
            steps += IsFar(interval, step.Length) ? 1 : interval / step.Length;
        }

        if (steps > 2d * times.Length)
            return null;

        var grid = new TimelineGrid(ctx, times, step.Length);
        if (step.FitsAll)
        {
            grid.PlaceFromFirst();
            return grid;
        }

        if (grid.FindRun() is not { } run)
            return null;

        if (!grid.PlaceFromRun(run.First, run.Last, period, step.BinWidth > 0))
            grid.PlaceFromFirst();

        return grid;
    }

    /// <summary>
    /// Is an interval too large for a number of steps with 32 bits? Excel counts it as one step.
    /// </summary>
    internal static bool IsFar(double interval, double step) => interval / step >= 2147483648d;

    private static int Round(double value) => (int)Math.Round(value, MidpointRounding.AwayFromZero);

    /// <summary>
    /// Count the steps from the first time to the last one.
    /// </summary>
    private void PlaceFromFirst()
    {
        var anchor = 0;
        var last = 0;
        for (var i = 1; i < _times.Length; ++i)
        {
            var steps = (_times[i] - _times[anchor]) / _step;
            var isAtEnd = i >= _times.Length - 2;
            var count = IsFar(_times[i] - _times[i - 1], _step) ? 1 : steps is 0.5 or 1.5 && !isAtEnd ? (int)steps : Round(steps);
            Positions[i] = Positions[i - 1] + count;
            if (count > 0)
                last = i;

            // Only the first point can have more than one time before the next position.
            if (count > 0 || Positions[i] == 0)
                anchor = i;
        }

        Last = last;
    }

    /// <summary>
    /// Find the best sequence of times with intervals near the step. It has a large number of intervals and a late end.
    /// </summary>
    private (int First, int Last)? FindRun()
    {
        (int, int)? run = null;
        var best = 0d;
        var first = 0;
        for (var i = 0; i < _times.Length; ++i)
        {
            if (i + 1 < _times.Length)
            {
                var interval = _times[i + 1] - _times[i];
                if (interval > (1 - Tolerance) * _step && interval < (1 + Tolerance) * _step)
                    continue;
            }

            var score = (i - first) * (_times[i] - _times[0]);
            if (score > best && (i - first >= 2 || first == 0))
            {
                best = score;
                run = (first, i);
            }

            first = i + 1;
        }

        return run;
    }

    /// <summary>
    /// Count the steps from a run to the first time and to the last time.
    /// </summary>
    /// <returns><c>false</c> if the times are not in the order of their positions.</returns>
    private bool PlaceFromRun(int runFirst, int runLast, CalendarPeriod? period, bool isBinStart)
    {
        var positions = _ctx.AllocateArray<int>(_times.Length);
        var marks = _ctx.AllocateArray<double>(_times.Length);
        _times.CopyTo(marks, 0);
        PlaceInDirection(positions, marks, period is null ? runLast : runFirst, -1);
        var last = PlaceInDirection(positions, marks, runFirst, 1);
        int? tailLast = null;
        if (period is null && !TryPlaceTail(positions.AsSpan(runLast), marks.AsSpan(runLast), runLast, out tailLast))
            return false;

        if (period is { Months: < 12 })
            PlaceByDate(positions, marks, period.Value, runFirst, runLast, isBinStart);

        if (!IsSorted(positions))
            return false;

        Last = (runLast + tailLast) ?? last;
        for (var i = 0; i < positions.Length; ++i)
            Positions[i] = positions[i] - positions[0];

        // Excel gives missing months a constant difference, although their numbers of days are different.
        if (period is null || (period.Value.Months >= 12 && !isBinStart))
        {
            if (tailLast is null)
                CorrectMarksAtGaps(positions, marks, runFirst);

            Marks = marks;
        }

        return true;
    }

    /// <summary>
    /// Count the steps from a start in one direction.
    /// </summary>
    /// <returns>The index of the time that is nearest to the last position.</returns>
    private int PlaceInDirection(int[] positions, double[] marks, int start, int direction)
    {
        var anchor = start;
        var nearest = start;
        var least = 0d;
        for (var i = start + direction; i >= 0 && i < _times.Length; i += direction)
        {
            var previous = i - direction;
            var steps = (_times[i] - _times[anchor]) / _step;

            // Backward, half a step goes to the later position if that is the next one.
            var isHalfBack = direction < 0 && steps % 1 == -0.5 && positions[previous] - positions[anchor] - steps < 2;
            var count = isHalfBack ? (int)steps : Round(steps);
            positions[i] = positions[anchor] + count;
            var error = Math.Abs(_times[i] - (_times[anchor] + count * _step));
            if (count != 0 && error <= Tolerance * _step)
            {
                anchor = i;
                nearest = i;
                least = 0;
                continue;
            }

            if (positions[i] != positions[nearest] || (least != 0 && error <= least))
            {
                nearest = i;
                least = error;
            }

            marks[i] = marks[previous] + (positions[i] - positions[previous]) * _step;
        }

        return nearest;
    }

    /// <summary>
    /// Count the steps of months, quarters and half years with the calendar.
    /// </summary>
    private void PlaceByDate(int[] positions, double[] marks, CalendarPeriod period, int runFirst, int runLast, bool isBinStart)
    {
        var final = _times.Length - 1;
        if (runLast < final && !isBinStart)
        {
            var position = positions[runLast] + Round(period.GetCount(_ctx, _times[runLast], _times[final]));
            if (position >= positions[final - 1])
                positions[final] = position;
        }

        var (first, last) = (0, runLast);
        if (runFirst == 0 && runLast < final)
            first = 1;
        else if (positions[runFirst] == positions[0])
            return;

        marks[last] = _times[last];
        for (var i = last - 1; i >= first; --i)
        {
            var mark = marks[i + 1];
            var count = (int)Math.Floor(period.GetCount(_ctx, mark, _times[i]) + 0.5);
            if (count == -1 && mark - _times[i] <= 0.5 * _step)
                count = 0;

            positions[i] = positions[i + 1] + count;
            marks[i] = period.Add(_ctx, mark, count);
            if (count != 0 && Math.Abs(marks[i] - _times[i]) <= Tolerance * _step)
                marks[i] = _times[i];
        }

        if (first == 1)
            positions[0] = positions[1] - 1;
    }

    /// <summary>
    /// Count the steps after the run from the last time to the run. This is necessary if the next time is not near a position, or
    /// if points are missing.
    /// </summary>
    /// <param name="positions">The positions from the end of the run.</param>
    /// <param name="marks">The marks from the end of the run.</param>
    /// <param name="runLast">The index of the last time of the run.</param>
    /// <param name="last">
    /// The index of the time that is nearest to the last position, or <c>null</c> if the steps do not change.
    /// </param>
    /// <returns><c>false</c> if the count is necessary, but the times are not in the order of their positions.</returns>
    private bool TryPlaceTail(Span<int> positions, Span<double> marks, int runLast, out int? last)
    {
        last = null;
        if (positions.Length < 2)
            return true;

        var times = _times.AsSpan(runLast);
        var next = positions[1] - positions[0];
        var isOffGrid = next <= 1 && Math.Abs(times[1] - times[0] - next * _step) > Tolerance * _step;
        var second = 1;
        while (second < positions.Length && positions[second] == positions[0])
            second++;

        // If the next time is on the grid, points must be missing immediately after the run.
        if (!isOffGrid && (second == positions.Length || positions[second] - positions[0] <= 1))
            return true;

        var newPositions = _ctx.AllocateArray<int>(positions.Length);
        positions.CopyTo(newPositions);
        var newMarks = _ctx.AllocateArray<double>(marks.Length);
        marks.CopyTo(newMarks);
        var newLast = PlaceBackward(times, newPositions, newMarks);
        if (!IsSorted(newPositions))
            return !isOffGrid;

        // The count must come back to the run.
        if (!isOffGrid && Math.Abs(newMarks[second] - (newPositions[second] - newPositions[0]) * _step - times[0]) > Tolerance * _step)
            return true;

        newPositions.CopyTo(positions);
        newMarks.CopyTo(marks);
        last = newLast;
        return true;
    }

    /// <summary>
    /// Count the steps from the last time to the first one. The position of the last time is a whole number of steps from the
    /// first one.
    /// </summary>
    /// <returns>The index of the time that is nearest to the last position.</returns>
    private int PlaceBackward(ReadOnlySpan<double> times, int[] positions, double[] marks)
    {
        var final = times.Length - 1;
        var (count, mark) = Project(times[0], times[final]);
        positions[final] = positions[0] + count;
        marks[final] = count != 0 && IsNear(times[final], mark) ? times[final] : mark;
        var (nearest, last) = (final, final);
        for (var i = final - 1; i >= 1; --i)
        {
            var (steps, projected) = Project(marks[i + 1], times[i]);
            positions[i] = positions[i + 1] + steps;
            if (steps != 0)
            {
                mark = projected;
                nearest = i;
            }
            else if (Math.Abs(times[i] - mark) < Math.Abs(times[nearest] - mark))
            {
                nearest = i;
                if (positions[i] == positions[final])
                    last = i;
            }

            marks[i] = nearest == i && IsNear(times[i], mark) ? times[i] : projected;
        }

        return positions[0] == positions[final] && Math.Abs(times[0] - mark) < Math.Abs(times[last] - mark) ? 0 : last;

        (int Count, double Mark) Project(double from, double to)
        {
            var steps = (to - from) / _step;
            var rounded = steps is -0.5 or -1.5 ? (int)steps : Round(steps);
            return (rounded, from + rounded * _step);
        }

        bool IsNear(double time, double position) => Math.Abs(time - position) <= Tolerance * _step;
    }

    /// <summary>
    /// If points are missing after the run, correct the marks on the two sides. The missing points are on a line between them.
    /// </summary>
    private void CorrectMarksAtGaps(int[] positions, double[] marks, int runFirst)
    {
        var before = 0;
        for (var i = 1; i < positions.Length; ++i)
        {
            var count = positions[i] - positions[before];
            if (count == 0)
                continue;

            if (i > runFirst && count > 1)
            {
                var error = _times[i] - _times[before] - count * _step;
                if (marks[i] == _times[i] && Math.Abs(error) <= Tolerance * _step)
                    marks[before] = _times[before];
                else
                    marks[i] = marks[before] + count * _step;
            }

            before = i;
        }
    }

    private static bool IsSorted(ReadOnlySpan<int> positions)
    {
        for (var i = 1; i < positions.Length; ++i)
        {
            if (positions[i] < positions[i - 1])
                return false;
        }

        return true;
    }
}
