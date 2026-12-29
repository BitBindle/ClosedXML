using System;
using System.Threading;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// The sort of the points of a timeline.
/// </summary>
/// <remarks>
/// The order of the points with the same time has an effect on the last digit of their sum. Excel has the order of the function
/// <c>qsort</c> of the C library of Microsoft. It is a quicksort, and a selection sort for a short part. The steps are from the project
/// DnaCalc, see <c>THIRD-PARTY-NOTICES.md</c>.
/// </remarks>
internal static class TimePointSort
{
    /// <summary>
    /// The largest number of points for the selection sort.
    /// </summary>
    private const int ShortLength = 8;

    /// <summary>
    /// Sort the points by their time. Points that are already in order stay as they are.
    /// </summary>
    /// <param name="points">The points. The method changes their order.</param>
    /// <param name="cancellationToken">Stops the sort. The quicksort is slow for some orders of the points.</param>
    internal static void Sort(Span<(double Time, double Value)> points, CancellationToken cancellationToken)
    {
        for (var i = 1; i < points.Length; ++i)
        {
            if (points[i - 1].Time > points[i].Time)
            {
                SortParts(points, cancellationToken);
                return;
            }
        }
    }

    private static void SortParts(Span<(double Time, double Value)> points, CancellationToken cancellationToken)
    {
        // The recursion sorts the shorter part, so its depth stays small.
        while (points.Length > ShortLength)
        {
            cancellationToken.ThrowIfCancellationRequested();
            var (low, high) = Partition(points);
            var before = points[..(high + 1)];
            var after = points[low..];
            var isBeforeShorter = before.Length < after.Length;
            SortParts(isBeforeShorter ? before : after, cancellationToken);
            points = isBeforeShorter ? after : before;
        }

        for (var last = points.Length - 1; last > 0; --last)
        {
            var largest = 0;
            for (var i = 1; i <= last; ++i)
            {
                if (points[i].Time > points[largest].Time)
                    largest = i;
            }

            Swap(points, largest, last);
        }
    }

    /// <summary>
    /// Divide the points at a pivot.
    /// </summary>
    /// <returns>The first index of the part after the pivot, and the last index of the part before the pivot.</returns>
    private static (int Low, int High) Partition(Span<(double Time, double Value)> points)
    {
        var end = points.Length - 1;
        var pivot = points.Length / 2;
        Order(points, 0, pivot);
        Order(points, 0, end);
        Order(points, pivot, end);
        var (low, high) = (0, end);
        while (true)
        {
            do
                low++;
            while (low <= end && (low == pivot || points[low].Time <= points[pivot].Time));

            do
                high--;
            while (high > pivot && points[high].Time > points[pivot].Time);

            if (high < low)
                break;

            Swap(points, low, high);
            if (pivot == high)
                pivot = low;
        }

        // The points before the pivot with the same time are already in their place.
        high++;
        if (pivot < high)
        {
            do
                high--;
            while (high > pivot && points[high].Time == points[pivot].Time);
        }

        if (pivot >= high)
        {
            do
                high--;
            while (high > 0 && points[high].Time == points[pivot].Time);
        }

        return (low, high);
    }

    private static void Order(Span<(double Time, double Value)> points, int first, int second)
    {
        if (points[first].Time > points[second].Time)
            Swap(points, first, second);
    }

    private static void Swap(Span<(double Time, double Value)> points, int first, int second)
    {
        (points[first], points[second]) = (points[second], points[first]);
    }
}
