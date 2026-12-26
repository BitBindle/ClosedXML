using System;
using System.Linq;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// The usual interval of a timeline.
/// </summary>
/// <remarks>
/// Microsoft documents only that the timeline has a constant step and that 30% of the points can be missing. The rules here are
/// from the project DnaCalc, see <c>THIRD-PARTY-NOTICES.md</c>. DnaCalc found them with recorded results of Excel.
/// </remarks>
/// <param name="Length">The length of the step.</param>
/// <param name="FitsAll">Is the step near each interval of the timeline?</param>
/// <param name="BinWidth">The width of the bin if the step is the start of a bin, or 0 if the step is one of the intervals.</param>
internal readonly record struct TimelineStep(double Length, bool FitsAll, double BinWidth = 0)
{
    /// <summary>
    /// Excel uses a histogram of the intervals with at most 3000 bins.
    /// </summary>
    private const int LastBin = 2999;

    /// <summary>
    /// Two intervals with a smaller difference are equal. It is approximately 0.03 seconds.
    /// </summary>
    private const double EqualDifference = 3e-7;

    /// <summary>
    /// Find the step with a histogram of the intervals between the points.
    /// </summary>
    /// <param name="intervals">The intervals in the order of the timeline. Each one is more than 0.</param>
    /// <returns><c>null</c> if the intervals have no usual length.</returns>
    internal static TimelineStep? Find(double[] intervals)
    {
        var (minimum, maximum) = (intervals.Min(), intervals.Max());
        if (minimum == maximum)
            return new TimelineStep(minimum, false);

        var span = maximum - minimum;

        // The order of the operations has an effect on the last digit, and an interval can be exactly on the edge of a bin.
        var finestWidth = Math.Max(minimum, 1e-5) / 5 / 5;
        var binCount = Math.Floor(span / finestWidth) + 1;
        if (!double.IsFinite(binCount))
            return null;

        var bins = new Bins(intervals, minimum, span / binCount);
        if (binCount <= 3)
        {
            var counts = bins.Count((int)binCount);
            var fullest = System.Array.IndexOf(counts, counts.Max());
            return new TimelineStep(bins.GetInterval(fullest) ?? bins.GetStart(fullest), true);
        }

        if (intervals.Length == 2)
            return null;

        if (intervals.Length == 3)
            return FindOfThree(bins, minimum, maximum, binCount) is { } length ? new TimelineStep(length, false) : null;

        if (span / finestWidth <= LastBin)
            return FindUsual(bins, (int)binCount, span);

        // The bins are wide if one interval is much longer than the others. If the step is only the start of a bin, narrower bins
        // near that step give a better one.
        var width = span / LastBin;
        var step = FindUsual(bins with { Width = width }, LastBin, null);
        while (step is { BinWidth: > 0, Length: var center })
        {
            var reach = center / 5 * 4;
            var narrower = finestWidth;
            while (2 * reach / narrower >= 2900)
                narrower *= 2;

            var start = center - Math.Floor(2 * reach / narrower) * (narrower / 2);
            step = FindUsual(new Bins(intervals, start, narrower), LastBin, null);
            if (narrower >= width || narrower == finestWidth)
                break;

            width = narrower;
        }

        return step;
    }

    /// <summary>
    /// Find a length that more than half of the intervals are near to. An interval is near if its bin starts within a tenth.
    /// </summary>
    /// <param name="bins">The bins of the histogram.</param>
    /// <param name="lastBin">The index of the last bin.</param>
    /// <param name="span">
    /// The difference between the longest and the shortest interval if the histogram has all intervals, otherwise <c>null</c>.
    /// </param>
    private static TimelineStep? FindUsual(Bins bins, int lastBin, double? span)
    {
        var total = bins.Intervals.Length;
        var counts = bins.Count(lastBin);
        var nearCounts = new int[counts.Length];
        for (var bin = 0; bin <= lastBin; ++bin)
        {
            nearCounts[bin] = counts[bin];
            for (var other = bin - 1; other >= 0 && IsNear(bin, other); --other)
                nearCounts[bin] += counts[other];

            for (var other = bin + 1; other <= lastBin && IsNear(bin, other); ++other)
                nearCounts[bin] += counts[other];
        }

        var most = nearCounts.Max();
        if (2 * most <= total || (most < 3 && most != total))
            return null;

        // A bin with the majority wins, but not against a much larger number of near intervals.
        var fullest = System.Array.IndexOf(counts, counts.Max());
        if (span is not null && 2 * counts[fullest] > total && !IsMuchMore(most, counts[fullest]))
            return new TimelineStep(bins.GetInterval(fullest) ?? bins.GetStart(fullest), counts[fullest] == total);

        var best = -1;
        for (var bin = 0; bin <= lastBin; ++bin)
        {
            if (nearCounts[bin] == most && (best < 0 || counts[bin] > counts[best]))
                best = bin;
        }

        for (var bin = 0; bin <= lastBin; ++bin)
        {
            if (counts[bin] > counts[best] && IsNear(best, bin) && !IsMuchMore(most, counts[bin]))
                return null;
        }

        var interval = bins.GetInterval(best);
        var fitsAll = most == total;
        return new TimelineStep(interval ?? bins.GetStart(best), fitsAll, interval is null && !fitsAll ? bins.Width : 0);

        // Without a division, a bin that is exactly on the edge is near.
        bool IsNear(int bin, int other) => span is { } width
            ? (10 * Math.Abs(other - bin) - bin) * width <= bins.Start * lastBin
            : bins.IsNear(bin, other);

        static bool IsMuchMore(int nearCount, int count) => nearCount - count >= 2 && 20 * (nearCount - count) >= 3 * nearCount;
    }

    /// <summary>
    /// Three intervals are too few for a majority. Two of them, or all of them, must be near one length.
    /// </summary>
    private static double? FindOfThree(Bins bins, double minimum, double maximum, double binCount)
    {
        var intervals = bins.Intervals;
        foreach (var interval in intervals)
        {
            if (intervals.Count(other => Math.Abs(other - interval) <= Math.Min(EqualDifference, 0.01 * Math.Min(interval, other))) > 1)
                return interval;
        }

        // The longest interval is after the last bin.
        var filled = intervals.Select(bins.GetBin).Where(bin => bin < binCount).Distinct().Order().ToArray();
        foreach (var bin in filled)
        {
            if (intervals.Count(interval => bins.GetBin(interval) == bin) > 1)
                return bins.GetInterval(bin) ?? bins.GetStart(bin);
        }

        foreach (var bin in filled)
        {
            if (AreAllNear(bins.GetStart(bin)))
                return GetFirst(bin);
        }

        var last = Math.Min(bins.GetBin(minimum / 0.9) + 1, binCount - 1);
        for (var bin = 0; bin <= last; ++bin)
        {
            if (AreAllNear(bins.GetStart(bin)))
                return bins.GetStart(bin);
        }

        foreach (var bin in filled)
        {
            // The longest interval counts with the start of its bin.
            var limit = 1.1 * bins.GetStart(bin);
            var isLongestNear = bins.IsNear(bin, bins.GetBin(maximum));
            if (intervals.Count(interval => bins.GetBin(interval) == bin ||
                                            (bins.GetBin(interval) > bin && (interval == maximum ? isLongestNear : interval < limit))) > 1)
                return GetFirst(bin);
        }

        return intervals[0] == minimum && intervals.Count(interval => interval < bins.GetStart(3)) > 1 ? minimum : null;

        bool AreAllNear(double length) => minimum >= 0.9 * length && maximum <= 1.1 * length;

        double GetFirst(double bin) => intervals.First(interval => bins.GetBin(interval) == bin);
    }

    /// <summary>
    /// The bins of a histogram of intervals.
    /// </summary>
    private readonly record struct Bins(double[] Intervals, double Start, double Width)
    {
        internal double GetBin(double interval) => Math.Floor((interval - Start) / Width);

        internal double GetStart(double bin) => Start + bin * Width;

        /// <summary>
        /// Is the start of the other bin within a tenth of the start of the bin?
        /// </summary>
        internal bool IsNear(double bin, double other) => 10 * Math.Abs(other - bin) - bin <= Start / Width;

        /// <summary>
        /// Get the number of the intervals in each bin.
        /// </summary>
        internal int[] Count(int lastBin)
        {
            var counts = new int[lastBin + 1];
            foreach (var interval in Intervals)
            {
                var bin = GetBin(interval);
                if (bin >= 0 && bin <= lastBin)
                    counts[(int)bin]++;
            }

            return counts;
        }

        /// <summary>
        /// Get the interval in the bin, or <c>null</c> if the bin has no interval or different ones.
        /// </summary>
        internal double? GetInterval(double bin)
        {
            double? first = null;
            foreach (var interval in Intervals)
            {
                if (GetBin(interval) != bin)
                    continue;

                first ??= interval;
                if (Math.Abs(interval - first.Value) > EqualDifference)
                    return null;
            }

            return first;
        }
    }
}
