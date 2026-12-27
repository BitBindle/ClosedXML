using System;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// Exponential smoothing with an additive error, an additive trend and an additive season (AAA). A series without a season (AAN)
/// has two phases, and their values are only rounding errors.
/// </summary>
/// <remarks>
/// Excel rounds only some operations two times, see <see cref="RegisterMath"/>. The other operations use the operators of C#. The
/// recorded results of Excel decide this for each operation, so the last digits change with a different choice.
///
/// Excel does not search the smoothing parameters in a continuous interval. It uses the best triple of a fixed list. The lists,
/// the initial state, the test of the last trend and the order of the operations are from the project DnaCalc, see
/// <c>THIRD-PARTY-NOTICES.md</c>.
/// </remarks>
internal sealed class SmoothingModel
{
    /// <summary>
    /// The gamma of a series without a season.
    /// </summary>
    private const double NoSeasonGamma = 1d / (1L << 52);

    /// <summary>
    /// The smallest beta. It is also the beta that Excel shows if the last trend is not stable.
    /// </summary>
    private const double LeastBeta = 0.001;

    /// <summary>
    /// Excel tests the triples in this order and uses the first of equal ones.
    /// </summary>
    private static readonly Parameters[] TrendParameters =
    [
        new(0.9, 0.001), new(0.75, 0.001), new(0.5, 0.001), new(0.25, 0.001), new(0.126, 0.001), new(0.1, 0.001),
        new(0.002, 0.001), new(0.833333, 0.0833333), new(0.166667, 0.0833333), new(0.998, 0.099), new(0.1, 0.099),
        new(0.126, 0.125), new(0.666667, 0.166667), new(0.333333, 0.166667), new(0.998, 0.249), new(0.25, 0.249),
        new(0.5, 0.25), new(0.998, 0.499), new(0.5, 0.499), new(0.666667, 0.5), new(0.998, 0.749), new(0.75, 0.749),
        new(0.833333, 0.75), new(0.998, 0.899), new(0.9, 0.899)
    ];

    private static readonly Parameters[] SeasonParameters =
    [
        new(0.751, 0.001, 0.001), new(0.501, 0.001, 0.001), new(0.251, 0.001, 0.001), new(0.126, 0.001, 0.001),
        new(0.998, 0.099, 0.001), new(0.126, 0.125, 0.001), new(0.998, 0.249, 0.001), new(0.5, 0.25, 0.001),
        new(0.251, 0.25, 0.001), new(0.998, 0.499, 0.001), new(0.501, 0.5, 0.001), new(0.998, 0.749, 0.001),
        new(0.751, 0.75, 0.001), new(0.998, 0.899, 0.001), new(0.833333, 0.0833333, 0.0833333),
        new(0.166667, 0.0833333, 0.0833333), new(0.833333, 0.75, 0.0833333), new(0.9, 0.001, 0.099),
        new(0.9, 0.899, 0.099), new(0.002, 0.001, 0.125), new(0.666667, 0.166667, 0.166667),
        new(0.333333, 0.166667, 0.166667), new(0.666667, 0.5, 0.166667), new(0.75, 0.001, 0.249),
        new(0.75, 0.749, 0.249), new(0.251, 0.001, 0.25), new(0.002, 0.001, 0.25), new(0.5, 0.25, 0.25),
        new(0.251, 0.25, 0.25), new(0.5, 0.001, 0.499), new(0.5, 0.499, 0.499), new(0.002, 0.001, 0.5),
        new(0.333333, 0.166667, 0.5), new(0.25, 0.001, 0.749), new(0.25, 0.249, 0.749), new(0.002, 0.001, 0.75),
        new(0.166667, 0.0833333, 0.75), new(0.1, 0.001, 0.899)
    ];

    /// <summary>
    /// The parameters for a season of two points in a series of five points.
    /// </summary>
    private static readonly Parameters[] ShortSeasonParameters =
    [
        new(0.751, 0.001, 0.001), new(0.501, 0.001, 0.001), new(0.251, 0.001, 0.001), new(0.126, 0.001, 0.001),
        new(0.002, 0.001, 0.125)
    ];

    private readonly double[] _values;
    private readonly double[] _predictions;
    private readonly bool _isSeasonal;

    /// <summary>
    /// The trend after each point.
    /// </summary>
    private readonly double[] _trends;

    /// <summary>
    /// The value of each phase of the season. The first item is the phase of the first point. A series without a season has two
    /// phases, and their values are only rounding errors.
    /// </summary>
    private readonly double[] _season;
    private Parameters _parameters;
    private double _level;
    private double _trend;

    private SmoothingModel(CalcContext ctx, double[] values, int period)
    {
        // The search for the parameters uses the extended series. The last state uses only the known values.
        var extended = Extend(ctx, values, period);
        var searched = extended.AsSpan();
        _isSeasonal = period > 1;
        var seasonStart = ctx.AllocateArray<double>(Math.Max(2, period));
        var levelStart = values[0];
        if (_isSeasonal)
            levelStart = GetSeasonStart(ctx, values, searched, seasonStart);

        var trendStart = GetTrend(searched, seasonStart);
        var parameters = !_isSeasonal ? TrendParameters : period == 2 && values.Length == 5 ? ShortSeasonParameters : SeasonParameters;

        _values = values;
        _predictions = ctx.AllocateArray<double>(values.Length);
        _trends = ctx.AllocateArray<double>(values.Length);
        _season = ctx.AllocateArray<double>(seasonStart.Length);

        // The search smooths only the points before the last ones, and it adds the squared errors of all points.
        var smoothedCount = searched.Length - GetTestLength(searched.Length, period);
        if (smoothedCount == 0)
            smoothedCount = searched.Length;

        var leastError = double.PositiveInfinity;
        _parameters = parameters[0];
        foreach (var candidate in parameters)
        {
            Start();
            var error = Smooth(ctx, searched, candidate, smoothedCount, GetErrorLimit(leastError), [], []);
            if (error < leastError)
            {
                leastError = error;
                _parameters = candidate;
            }
        }

        Start();
        SquaredErrors = Smooth(ctx, values, _parameters, values.Length, double.PositiveInfinity, _predictions, _trends);
        if (!IsTrendStable())
        {
            _level = values[^1] - _season[(values.Length - 1) % Period];
            _trend = trendStart;
            _parameters = _parameters with { Beta = LeastBeta };
        }

        // The mean of the season is a part of the level. The order of the sum starts at the last point.
        var mean = 0d;
        for (var i = 0; i < Period; ++i)
            mean += _season[(values.Length + Period - 1 - i) % Period];

        mean /= Period;
        _level = _isSeasonal ? _level + mean : RegisterMath.Add(_level, mean);
        for (var i = 0; i < Period; ++i)
            _season[i] -= mean;

        void Start()
        {
            seasonStart.CopyTo(_season, 0);
            _trend = trendStart;
            _level = Subtract(levelStart, trendStart);
        }
    }

    /// <summary>
    /// The number of phases.
    /// </summary>
    private int Period => _season.Length;

    /// <summary>
    /// The sum of the squared differences of the values and the predictions one step ahead.
    /// </summary>
    private double SquaredErrors { get; }

    /// <summary>
    /// Find the parameters and the last state of the model.
    /// </summary>
    /// <param name="ctx">The context of the formula.</param>
    /// <param name="values">The values of the series, at least two.</param>
    /// <param name="period">The number of points of a season, or 1 for a series without a season.</param>
    internal static SmoothingModel Fit(CalcContext ctx, double[] values, int period) => new(ctx, values, period);

    /// <summary>
    /// Get the value for a whole number of steps after the last point. The number is negative for a point in the series.
    /// </summary>
    internal double GetForecast(double steps)
    {
        var phase = (int)((_values.Length - 1 + (long)steps) % Period);
        var level = Add(_level, Multiply(steps, _trend));
        return Add(level, _season[phase < 0 ? phase + Period : phase]);
    }

    /// <summary>
    /// Get the variance of the forecast for a whole number of steps after the last point.
    /// </summary>
    internal double GetVariance(double steps)
    {
        if (steps == 0)
            return 0;

        var (alpha, beta, gamma) = _parameters;
        var seasons = Math.Floor((steps - 1) / Period);
        var trendFactor = 1 + (steps - 1) * (steps * alpha * beta + steps * (2 * steps - 1) * beta * beta / 6 + alpha * alpha);
        var seasonFactor = gamma * seasons * (2 * alpha + gamma + Period * beta * (seasons + 1));
        return SquaredErrors / _values.Length * RegisterMath.Add(trendFactor, seasonFactor);
    }

    /// <summary>
    /// Get one of the first seven statistics of <c>FORECAST.ETS.STAT</c>.
    /// </summary>
    internal double GetStatistic(int type)
    {
        switch (type)
        {
            case 1:
                return _parameters.Alpha;
            case 2:
                return _parameters.Beta;
            case 3:
                return _parameters.Gamma;
        }

        // The errors are the errors of the last points.
        var count = GetTestLength(_values.Length, _isSeasonal ? Period : 1);
        var start = _values.Length - count;
        var (absolute, relative, squared) = (0d, 0d, 0d);
        for (var i = start; i < _values.Length; ++i)
        {
            var error = Math.Abs(_values[i] - _predictions[i]);
            absolute += error;
            squared = Add(squared, Multiply(error, error));
            var size = (Math.Abs(_values[i]) + Math.Abs(_predictions[i])) / 2;
            if (size != 0)
                relative += error / size;
        }

        switch (type)
        {
            case 5:
                return relative / count;
            case 6:
                return absolute / count;
            case 7:
                return RegisterMath.Sqrt(squared / count);
        }

        // The scale is the mean change of the values before the last points.
        var scaleCount = start == 0 ? count : start;
        var changes = 0d;
        for (var i = 1; i < scaleCount; ++i)
            changes += Math.Abs(_values[i] - _values[i - 1]);

        return changes == 0 ? 0 : RegisterMath.Divide(absolute / count, changes / (scaleCount - 1));
    }

    private static double Add(double x, double y) => TimeSeries.ToZeroIfTooLarge(RegisterMath.Add(x, y));

    private static double Subtract(double x, double y) => TimeSeries.ToZeroIfTooLarge(RegisterMath.Subtract(x, y));

    private static double Multiply(double x, double y) => TimeSeries.ToZeroIfTooLarge(RegisterMath.Multiply(x, y));

    /// <summary>
    /// Get the limit of the squared errors for the next triple. Excel keeps a tenth of the least sum for a series without a
    /// season. The rounding of the two operations can move the limit below the least sum.
    /// </summary>
    private double GetErrorLimit(double leastError)
    {
        return _isSeasonal ? leastError : XLMath.ToZeroIfSubnormal(XLMath.ToZeroIfSubnormal(leastError * 0.1) / 0.1);
    }

    /// <summary>
    /// The number of the last points that test the parameters.
    /// </summary>
    private static int GetTestLength(int length, int period)
    {
        return length <= 10 ? length : (int)Math.Min(length * 4L / 10, Math.Max(Math.Max(10, 2 * period), (length + 4) / 5));
    }

    /// <summary>
    /// Add points to a series that is shorter than 3.5 seasons, or than 7 points without a season. The new points repeat the
    /// first season with the mean trend of the phases.
    /// </summary>
    private static double[] Extend(CalcContext ctx, double[] values, int period)
    {
        // Without a season, the first two points repeat.
        var cycle = Math.Max(2, period);
        var length = (7 * cycle + 1) / 2;
        if (values.Length >= length)
            return values;

        var trend = 0d;
        if (period == 1)
        {
            trend = GetTrend(values, [0]);
        }
        else
        {
            var phaseValues = ctx.AllocateArray<double>((values.Length - 1) / period + 1);
            for (var phase = 0; phase < period; ++phase)
            {
                var count = 0;
                for (var i = phase; i < values.Length; i += period)
                    phaseValues[count++] = values[i];

                if (count > 1)
                    trend += GetTrend(phaseValues.AsSpan(0, count), [0]);
            }

            trend = trend / period / period;
        }

        var extended = ctx.AllocateArray<double>(length);
        values.CopyTo(extended, 0);
        for (var i = values.Length; i < length; ++i)
            extended[i] = values[i % cycle] + (i - i % cycle) * trend;

        return extended;
    }

    /// <summary>
    /// Get the season and the level before the first point. The season is the mean difference from the moving average of two
    /// seasons.
    /// </summary>
    private static double GetSeasonStart(CalcContext ctx, double[] values, ReadOnlySpan<double> extended, Span<double> season)
    {
        var period = season.Length;
        var window = 2 * period;
        var sum = 0d;
        foreach (var value in extended[..window])
            sum += value;

        var counts = ctx.AllocateArray<int>(period);
        var averageCount = Math.Min(extended.Length, 5 * period) - window;
        for (var i = 0; i < averageCount; ++i)
        {
            if (i > 0)
                sum = sum - extended[i - 1] + extended[i + window - 1];

            var position = i + period / 2 - 1;
            season[position % period] = Subtract(Add(season[position % period], extended[position]), sum / window);
            counts[position % period]++;
        }

        var mean = 0d;
        for (var phase = period - 1; phase >= 0; --phase)
        {
            season[phase] /= counts[phase];
            mean += season[phase];
        }

        mean /= period;
        var level = values[0] - season[0] + mean;
        for (var phase = 0; phase < period; ++phase)
            season[phase] -= mean;

        return level;
    }

    /// <summary>
    /// Get the slope of the regression line through the values without the season.
    /// </summary>
    private static double GetTrend(ReadOnlySpan<double> values, ReadOnlySpan<double> season)
    {
        var (sumX, sumY, sumXx, sumXy) = (0d, 0d, 0d, 0d);
        for (var i = 0; i < values.Length; ++i)
        {
            var x = i + 1d;
            var y = values[i] - season[i % season.Length];
            sumX += x;
            sumY += y;
            sumXx += x * x;
            sumXy += x * y;
        }

        return (values.Length * sumXy - sumX * sumY) / (values.Length * sumXx - sumX * sumX);
    }

    /// <summary>
    /// Smooth the first points and predict the others from the state after them.
    /// </summary>
    /// <returns>The sum of the squared errors, or infinity if it is more than the limit.</returns>
    private double Smooth(CalcContext ctx, ReadOnlySpan<double> values, Parameters parameters, int smoothedCount, double limit, Span<double> predictions, Span<double> trends)
    {
        var (alpha, beta, gamma) = parameters;
        var squaredErrors = 0d;
        var phase = 0;
        for (var i = 0; i < values.Length; ++i)
        {
            if (i % 4096 == 0)
                ctx.ThrowIfCancelled();

            var prediction = Add(Add(_level, _trend), _season[phase]);
            var error = Subtract(values[i], prediction);
            squaredErrors = Add(squaredErrors, Multiply(error, error));
            if (squaredErrors > limit)
                return double.PositiveInfinity;

            if (i < smoothedCount)
            {
                _level = Add(_level, Add(_trend, GetPart(alpha, error)));
                _trend = Add(_trend, GetPart(beta, error));
                _season[phase] = Add(_season[phase], GetPart(gamma, error));
            }
            else
            {
                _level = Add(_level, _trend);
            }

            if (!predictions.IsEmpty)
            {
                predictions[i] = prediction;
                trends[i] = _trend;
            }

            phase = phase + 1 == Period ? 0 : phase + 1;
        }

        return squaredErrors;

        static double GetPart(double parameter, double error) => XLMath.ToZeroIfSubnormal(Multiply(parameter, error));
    }

    /// <summary>
    /// Is the mean trend of the last half of the points at least its standard deviation? Else the trend has no clear direction.
    /// </summary>
    private bool IsTrendStable()
    {
        // The number of trends is odd for some lengths, but Excel divides by the rounded half.
        var length = _values.Length;
        var trendCount = (length <= 10 ? length : (length + 1) / 2) - 1;
        var half = length <= 10 ? length : length / 2;
        var (sum, squares) = (0d, 0d);
        foreach (var trend in _trends.AsSpan(length - trendCount))
        {
            sum = RegisterMath.Add(sum, trend);
            squares = Add(squares, Multiply(trend, trend));
        }

        var divisor = half - 1d;
        var variance = RegisterMath.Subtract(RegisterMath.Divide(squares, divisor), RegisterMath.Divide(Multiply(sum, sum), divisor * divisor));
        var deviation = RegisterMath.Multiply(Math.Sqrt(Math.Abs(variance)), half);
        return Math.Abs(RegisterMath.Divide(sum, divisor)) >= RegisterMath.Divide(deviation, divisor);
    }

    /// <summary>
    /// The smoothing parameters of the level, of the trend and of the season.
    /// </summary>
    private readonly record struct Parameters(double Alpha, double Beta, double Gamma = NoSeasonGamma);
}
