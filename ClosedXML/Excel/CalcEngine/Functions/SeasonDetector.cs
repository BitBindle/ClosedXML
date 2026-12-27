using System;
using System.Collections.Generic;
using System.Linq;
using System.Numerics;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// Finds the number of points of a season in a series. The method is AUTOPERIOD: the spectrum of the series suggests periods,
/// and a period counts if the autocorrelation has a hill there.
/// </summary>
/// <remarks>
/// <para>
/// Vlachos, M., Yu, P., Castelli, V. (2005). On Periodicity Detection and Structural Periodic Similarity.
/// </para>
/// <para>
/// Microsoft does not document the method of Excel. The limits and the choice between more than one period are from the
/// project DnaCalc, see <c>THIRD-PARTY-NOTICES.md</c>. DnaCalc found them with recorded results of Excel.
/// </para>
/// </remarks>
internal sealed class SeasonDetector
{
    /// <summary>
    /// The autocorrelation of a season is larger than this value.
    /// </summary>
    private const double LeastCorrelation = 0.45;

    /// <summary>
    /// The longest short period. Its hill has only a few lags, so other rules apply.
    /// </summary>
    private const int LongestShort = 5;

    private readonly int _count;
    private readonly double[] _power;
    private readonly double[] _correlation;

    private SeasonDetector(CalcContext ctx, double[] residuals)
    {
        _count = residuals.Length;
        _power = GetPower(ctx, residuals);
        _correlation = GetCorrelation(ctx, residuals);
    }

    /// <summary>
    /// The longest period that the function can find.
    /// </summary>
    private int LongestPeriod => 2 * _count / 5;

    /// <summary>
    /// Get the number of points of a season, or 1 if the series has no season.
    /// </summary>
    internal static int GetPeriod(CalcContext ctx, double[] values)
    {
        // A shorter series has no period of 2 points.
        if (values.Length < 5)
            return 1;

        var residuals = GetResiduals(ctx, values);
        if (residuals is null)
            return 1;

        return new SeasonDetector(ctx, residuals).Detect(values);
    }

    private int Detect(double[] values)
    {
        var top = GetLargest(_power, 1, _power.Length - 1);

        // Round a half down.
        var topPeriod = (2 * _count - top + 2 * top - 1) / (2 * top);
        var isDominant = IsDominant(top, topPeriod);
        if (_count <= 10)
            return isDominant ? topPeriod : 1;

        var meanPower = _power.Sum() / (_power.Length - 1);
        var seasons = GetSeasons(meanPower);
        var longSeason = GetLongSeason(seasons);
        if (longSeason > 0)
        {
            var power = GetPowerAt(longSeason);
            if (isDominant && _power[top] > 2 * power && (seasons.Count > 1 || IsDouble(longSeason, topPeriod)))
                return topPeriod;

            if (!seasons.Exists(season => season <= LongestShort && IsBetterShortSeason(season, longSeason)))
                return longSeason;
        }

        seasons.RemoveAll(static season => season > LongestShort);
        if ((isDominant || IsOutlier(top, topPeriod, meanPower)) && !seasons.Contains(topPeriod))
            seasons.Add(topPeriod);

        var period = 1;
        var largestAmplitude = double.NegativeInfinity;
        foreach (var season in seasons)
        {
            var amplitude = GetAmplitude(values, season);
            if (amplitude > largestAmplitude)
            {
                largestAmplitude = amplitude;
                period = season;
            }
        }

        return period;
    }

    /// <summary>
    /// Does a short period have approximately twice the power of each other one?
    /// </summary>
    private bool IsDominant(int top, int topPeriod)
    {
        if (topPeriod < 2 || topPeriod > Math.Min(LongestPeriod, LongestShort))
            return false;

        var second = 0d;
        for (var cycles = 1; cycles < _power.Length; ++cycles)
        {
            if (cycles != top)
                second = Math.Max(second, _power[cycles]);
        }

        return second > 0 && _power[top] * _count >= second * (2d * _count - 3);
    }

    /// <summary>
    /// Is the power of a long period more than 2.5 standard deviations above the mean?
    /// </summary>
    private bool IsOutlier(int top, int topPeriod, double meanPower)
    {
        if (topPeriod <= LongestShort || topPeriod > LongestPeriod)
            return false;

        var bins = _power.Length - 1;
        var squares = _power.Sum(static power => power * power);
        var deviation = Math.Sqrt(Math.Max(squares / (bins - 1) - meanPower * meanPower, 0));
        return _power[top] - meanPower > 2.5 * deviation;
    }

    /// <summary>
    /// Get the periods that the spectrum suggests and that have a hill in the autocorrelation.
    /// </summary>
    private List<int> GetSeasons(double meanPower)
    {
        var suggested = new List<(int Cycles, int Period)>();
        for (var cycles = 2; cycles < _power.Length; ++cycles)
        {
            var period = (2 * _count + cycles) / (2 * cycles);
            if (_power[cycles] >= meanPower && period >= 3 && period <= LongestPeriod)
                suggested.Add((cycles, period));
        }

        // A long period needs one of the three largest powers, or four times the power of its neighbors.
        var third = suggested.Where(static x => x.Period > 3).Select(x => _power[x.Cycles]).OrderDescending().Skip(2).FirstOrDefault();
        var seasons = new List<int>();
        int? spansThree = null;
        foreach (var (cycles, period) in suggested)
        {
            var window = Window.Create(period, _count);
            if (period > 3 && window.First <= 3)
                spansThree = window.Last;

            var next = cycles + 1 < _power.Length ? _power[cycles + 1] : 0;
            var isStrong = _power[cycles] >= third || _power[cycles] > 4 * Math.Max(_power[cycles - 1], next);
            var hill = GetHill(window, period);
            var season = hill;
            if (hill == 0)
                season = isStrong ? GetHalfSeason(window) : 0;
            else if (!IsSeason(hill, period, window, isStrong, spansThree))
                season = 0;

            if (season > 0 && !seasons.Contains(season))
                seasons.Add(season);
        }

        return seasons;
    }

    /// <summary>
    /// Get the lag of the top of the hill near the period, or 0 if there is no hill.
    /// </summary>
    private int GetHill(Window window, int period)
    {
        var coreCrest = GetLargest(_correlation, window.First, Math.Min(Math.Max(window.CoreEnd, period), _count - 1));
        if (!window.HasTwoLines)
        {
            // Too few lags. Test the two lags before and after the top.
            var lag = period == 3 ? 3 : coreCrest;
            var around = new Window(Math.Max(lag - 2, 0), lag + 2, lag + 2);
            return lag <= LongestShort && lag + 2 < _count && IsHill(around) ? lag : 0;
        }

        var crest = GetLargest(_correlation, window.First, window.Last);
        if (IsHill(window))
        {
            // The top of a period of 4 points can be after the core.
            var isAfterCore = period == 4 && _correlation[coreCrest] <= LeastCorrelation;
            return period <= 4 && !isAfterCore ? coreCrest : crest;
        }

        // The hill of a short period can end before the last lags of the window.
        if (period > LongestShort || crest is not (4 or 5) || crest >= window.Last || !IsCrest(crest))
            return 0;

        var shorter = window with { CoreEnd = window.CoreEnd - 1, Last = window.Last - 1 };
        var core = window with { CoreEnd = window.CoreEnd - 2, Last = window.CoreEnd };
        return !shorter.HasTwoLines || IsHill(shorter) || IsHill(core) ? crest : 0;
    }

    /// <summary>
    /// Is the top of a hill a season?
    /// </summary>
    private bool IsSeason(int lag, int period, Window window, bool isStrong, int? spansThree)
    {
        if (lag < 3 || lag > LongestPeriod || _correlation[lag] <= LeastCorrelation || _correlation[lag] <= _correlation[lag - 1])
            return false;

        if (lag > LongestShort)
            return isStrong && lag != window.First && lag != window.Last;

        if (lag == 3 && spansThree is null)
            return false;

        // A short period needs a correlation that decreases after it, or a second hill at two periods.
        if ((lag == 4 && FallsAfter(4)) || (lag == 5 && IsCrest(5) && FitLine(6, 9).Slope < 0))
            return true;

        // The second hill of a lag before the suggested period does not count.
        if (lag > 3 && lag < period)
            return false;

        var last = lag == 3 ? Math.Max(spansThree!.Value, window.Last) : window.Last;
        var from = Math.Max(2 * window.First, lag + 2);
        var to = Math.Min(2 * last, _count - 1);
        if (window.First < 2 || 2 * window.Last >= _count || from > to)
            return false;

        var second = GetLargest(_correlation, from, to);
        return second / 2 == lag && FallsAfter(second);
    }

    /// <summary>
    /// Get the half of the top of a hill at two periods, or 0. In a series with a sharp pattern, the correlation at one period
    /// can be large only for one lag. That is too narrow for a hill.
    /// </summary>
    private int GetHalfSeason(Window window)
    {
        if (2 * window.Last >= _count)
            return 0;

        var twice = new Window(2 * window.First, 2 * window.Last - 2, 2 * window.Last);
        if (!IsHill(twice))
            return 0;

        var crest = GetLargest(_correlation, twice.First, twice.Last);
        var half = crest / 2;
        return half >= 4 && half <= LongestPeriod && half != window.Last
               && _correlation[half] > LeastCorrelation
               && IsCrest(crest)
               && _correlation[crest] > _correlation[crest - 2]
               && (half > LongestShort || FallsAfter(crest))
            ? half
            : 0;
    }

    /// <summary>
    /// Get the best long period, or 0. The larger correlation wins, but not against more than twice the power.
    /// </summary>
    private int GetLongSeason(List<int> seasons)
    {
        var best = 0;
        foreach (var season in seasons.Where(static season => season > LongestShort).Order())
        {
            if (best == 0)
            {
                best = season;
                continue;
            }

            var (bestPower, power) = (GetPowerAt(best), GetPowerAt(season));
            if (_correlation[season] > _correlation[best] ? bestPower <= 2 * power : power > 2 * bestPower)
                best = season;
        }

        return best;
    }

    /// <summary>
    /// Is a short season better than a long one? More than twice the power is better. A season of 4 or 5 points is also better
    /// with the larger correlation, but not against more than twice the power.
    /// </summary>
    private bool IsBetterShortSeason(int season, int longSeason)
    {
        var (power, longPower) = (GetPowerAt(season), GetPowerAt(longSeason));
        return power > 2 * longPower || (season > 3 && _correlation[season] > _correlation[longSeason] && longPower <= 2 * power);
    }

    /// <summary>
    /// Are two cycles of the period one odd season?
    /// </summary>
    private bool IsDouble(int season, int period)
    {
        var half = season / 2;
        return season % 2 == 1 && (period == half || period == half + 1)
               && _correlation[half] >= LeastCorrelation && _correlation[half + 1] >= LeastCorrelation;
    }

    /// <summary>
    /// Get the power of the frequency nearest to one cycle in the lag.
    /// </summary>
    private double GetPowerAt(int lag)
    {
        var below = _count / lag;
        return _power[below < _power.Length - 1 && GetDistance(below + 1) < GetDistance(below) ? below + 1 : below];

        double GetDistance(int cycles) => Math.Abs(1d / lag - (double)cycles / _count);
    }

    private bool FallsAfter(int lag) => lag + 2 < _count && _correlation[lag + 1] > _correlation[lag + 2];

    private bool IsCrest(int lag)
    {
        return lag + 1 < _count && _correlation[lag] > _correlation[lag - 1] && _correlation[lag] > _correlation[lag + 1];
    }

    /// <summary>
    /// Does the correlation increase and then decrease in the window? The test fits two lines with one common lag. The slopes
    /// are relative to the slope of the lags near the window.
    /// </summary>
    private bool IsHill(Window window)
    {
        if (!window.HasTwoLines)
            return false;

        var falls = new LineFit[window.Last - window.First + 1];
        var line = new LineFit();
        for (var lag = window.Last; lag >= window.First; --lag)
            falls[lag - window.First] = line = line.Add(lag, _correlation[lag]);

        var leastError = double.PositiveInfinity;
        var (rise, fall) = (0d, 0d);
        line = new LineFit();
        for (var lag = window.First; lag <= window.Last - 2; ++lag)
        {
            line = line.Add(lag, _correlation[lag]);
            var other = falls[lag - window.First];
            if (lag >= window.First + 2 && line.MeanSquaredError + other.MeanSquaredError < leastError)
            {
                leastError = line.MeanSquaredError + other.MeanSquaredError;
                (rise, fall) = (line.Slope, other.Slope);
            }
        }

        var level = 0d;
        var start = Math.Max(window.First - 3, 2);
        if (start < window.First)
        {
            var outside = FitLine(start, window.First - 1);
            for (var lag = window.CoreEnd + 1; lag <= Math.Min(window.CoreEnd + 3, _count - 1); ++lag)
                outside = outside.Add(lag, _correlation[lag]);

            if (outside.Count > 1)
                level = outside.Slope;
        }

        return rise > level && level > fall;
    }

    private LineFit FitLine(int first, int last)
    {
        var line = new LineFit();
        for (var lag = first; lag <= last; ++lag)
            line = line.Add(lag, _correlation[lag]);

        return line;
    }

    private static int GetLargest(double[] values, int first, int last)
    {
        var largest = first;
        for (var i = first + 1; i <= last; ++i)
        {
            if (values[i] > values[largest])
                largest = i;
        }

        return largest;
    }

    /// <summary>
    /// Get the differences of the values from their regression line. The largest difference is 1 or -1.
    /// </summary>
    /// <returns><c>null</c> if all values are on the line.</returns>
    private static double[]? GetResiduals(CalcContext ctx, double[] values)
    {
        var count = (double)values.Length;
        var (sumX, sumY, sumXx, sumXy) = (0d, 0d, 0d, 0d);
        for (var i = 0; i < values.Length; ++i)
        {
            var x = i + 1d;
            sumX += x;
            sumY += values[i];
            sumXx += x * x;
            sumXy += x * values[i];
        }

        var slope = (count * sumXy - sumX * sumY) / (count * sumXx - sumX * sumX);
        var intercept = sumY / count - slope * (sumX / count);
        var residuals = ctx.AllocateArray<double>(values.Length);
        for (var i = 0; i < values.Length; ++i)
            residuals[i] = values[i] - (intercept + slope * (i + 1));

        var mean = residuals.Sum() / count;
        var largest = residuals.Max(residual => Math.Abs(residual - mean));
        if (!double.IsNormal(largest))
            return null;

        for (var i = 0; i < residuals.Length; ++i)
            residuals[i] = (residuals[i] - mean) / largest;

        return residuals;
    }

    /// <summary>
    /// Get the power of each whole number of cycles in the series, up to half of the number of points. The item 0 is 0. A cosine
    /// decreases the first and the last tenth of the series.
    /// </summary>
    private static double[] GetPower(CalcContext ctx, double[] residuals)
    {
        var count = residuals.Length;
        var ends = count / 10;
        var tapered = ctx.AllocateArray<double>(count);
        for (var i = 0; i < count; ++i)
        {
            var fromEnd = Math.Min(i, count - 1 - i);
            tapered[i] = fromEnd < ends ? residuals[i] * 0.5 * (1 - CircularMath.Cos(Math.PI * (fromEnd + 0.5) / ends)) : residuals[i];
        }

        var mean = tapered.Sum() / count;
        for (var i = 0; i < count; ++i)
            tapered[i] -= mean;

        var spectrum = FourierTransform.Transform(ctx, tapered);
        var power = ctx.AllocateArray<double>(count / 2 + 1);
        for (var cycles = 1; cycles < power.Length; ++cycles)
            power[cycles] = spectrum[cycles].Real * spectrum[cycles].Real + spectrum[cycles].Imaginary * spectrum[cycles].Imaginary;

        return power;
    }

    /// <summary>
    /// Get the mean product of two points with a distance of 0, 1, 2... points, relative to the mean square.
    /// </summary>
    private static double[] GetCorrelation(CalcContext ctx, double[] residuals)
    {
        var correlation = FourierTransform.AutoCorrelate(ctx, residuals);
        var energy = correlation[0];
        for (var lag = 0; lag < correlation.Length; ++lag)
            correlation[lag] = correlation[lag] / energy * correlation.Length / (correlation.Length - lag);

        return correlation;
    }

    /// <summary>
    /// Get the size of the first harmonic of a period, in the last full periods of the series.
    /// </summary>
    private static double GetAmplitude(double[] values, int period)
    {
        var used = values.Length / period * period;
        var sum = Complex.Zero;
        for (var i = 0; i < used; ++i)
        {
            var (sin, cos) = CircularMath.SinCos(2 * Math.PI * (i % period) / period);
            sum += values[values.Length - used + i] * new Complex(cos, sin);
        }

        return sum.Magnitude / used;
    }

    /// <summary>
    /// The lags of the autocorrelation near a period: the core between the neighbor frequencies, and two more lags for the shape.
    /// </summary>
    private readonly record struct Window(int First, int CoreEnd, int Last)
    {
        /// <summary>
        /// Can the window have two lines with three lags or more?
        /// </summary>
        internal bool HasTwoLines => Last >= First + 4;

        internal static Window Create(int period, int count)
        {
            var coreEnd = DivideRounded((long)count * period, count - period) - 1;
            return new Window(Math.Max(DivideRounded((long)count * period, count + period) - 1, 1), coreEnd, Math.Min(coreEnd + 2, count - 1));
        }

        private static int DivideRounded(long dividend, long divisor) => (int)((2 * dividend + divisor) / (2 * divisor));
    }

    /// <summary>
    /// A regression line that can get more points.
    /// </summary>
    private readonly record struct LineFit(int Count, double MeanX, double MeanY, double SquaresX, double SquaresY, double Products)
    {
        internal double Slope => Products / SquaresX;

        internal double MeanSquaredError => Math.Max(SquaresY - Products * Products / SquaresX, 0) / Count;

        internal LineFit Add(double x, double y)
        {
            var count = Count + 1;
            var (deltaX, deltaY) = (x - MeanX, y - MeanY);
            var (meanX, meanY) = (MeanX + deltaX / count, MeanY + deltaY / count);
            return new LineFit(count, meanX, meanY,
                SquaresX + deltaX * (x - meanX),
                SquaresY + deltaY * (y - meanY),
                Products + deltaX * (y - meanY));
        }
    }
}
