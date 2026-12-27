using System;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// The functions that the statistical distributions use: the gamma function, the regularized incomplete beta functions, and
/// their inverse. A probability in a tail has the same relative accuracy as the other probabilities.
/// </summary>
/// <remarks>
/// Each loop has a limit. If the continued fraction of the beta function does not converge, the result is
/// <see cref="double.NaN"/>.
/// </remarks>
internal static class SpecialFunctions
{
    /// <summary>
    /// The limit of a series or a continued fraction. The number of terms grows with the square root of the parameters.
    /// </summary>
    private const int MaxTerms = 1_000_000;

    /// <summary>
    /// A term with this ratio to the sum does not change the sum.
    /// </summary>
    private const double Epsilon = 1e-17;

    /// <summary>
    /// The smallest number that has the full number of digits.
    /// </summary>
    internal const double MinNormal = 2.2250738585072014E-308;

    private static readonly double LogSqrt2Pi = ElementaryMath.Log(2 * Math.PI) / 2;

    /// <summary>
    /// The value of <c>e^x-1</c>. It is also exact for a value that is so small that <c>e^x-1</c> loses digits.
    /// </summary>
    internal static double ExpMinusOne(double x)
    {
        // The quotient removes the rounding error of the power.
        var power = Math.Exp(x);
        if (power == 1)
            return x;

        return Math.Abs(x) > 1 ? power - 1 : (power - 1) * x / ElementaryMath.Log(power);
    }

    /// <summary>
    /// The gamma function. The result is not a finite number at 0, at negative whole numbers and for a large value.
    /// </summary>
    internal static double Gamma(double x)
    {
        if (x <= 0 && Math.Truncate(x) == x)
            return double.NaN;

        if (x < 0.5)
        {
            // The reflection formula. The sine of the difference to the nearest whole number is exact.
            var nearest = Math.Round(x);
            var sine = CircularMath.Sin(Math.PI * (x - nearest));
            return Math.PI / ((nearest % 2 == 0 ? sine : -sine) * Gamma(1 - x));
        }

        // The function is infinite above 171.62.
        if (x > 172)
            return double.PositiveInfinity;

        var product = 1d;
        while (x >= 2)
        {
            x -= 1;
            product *= x;
        }

        return x == 1 ? product : product * Math.Exp(LogGamma(x));
    }

    /// <summary>
    /// The natural logarithm of the gamma function. Excel calculates it with a rational function for each of three intervals.
    /// </summary>
    /// <param name="x">A number greater than 0.</param>
    internal static double LogGamma(double x)
    {
        const double minCenter = 0.7;
        const double minSeries = 8;
        if (x < minCenter)
            return RegisterMath.Subtract(LogGammaOfCenter(RegisterMath.Add(x, 1)), ElementaryMath.Log(x));

        if (x < minSeries)
            return LogGammaOfCenter(x);

        // Stirling's formula.
        var product = RegisterMath.Multiply(x - 0.5, ElementaryMath.Log(x));
        var sum = RegisterMath.Add(RegisterMath.Subtract(product, x), ProbabilityMass.LogSqrt2Pi);
        return RegisterMath.Add(sum, ProbabilityMass.GetStirlingSeries(x));
    }

    /// <summary>
    /// The natural logarithm of the gamma function for a number from 0.7 to 8.
    /// </summary>
    private static double LogGammaOfCenter(double x)
    {
        ReadOnlySpan<double> numeratorNearOne =
        [
            -0.0013197882040786866, -0.04911446265811902, -0.38022218164752886, -0.9139496999798583, -0.6484448947931473,
            0.08444954272660925, 0.17824801801297252, 0.03713648410519788, 0.0017229588753124984, 4.584763696465309E-06
        ];
        ReadOnlySpan<double> denominatorNearOne =
        [
            0.00024414062500000005, 0.015179725319263595, 0.1811125816700855, 0.7090705046673076, 1.097293435412016,
            0.7156609687242211, 0.19252471992099643, 0.018873569341735803, 0.00046920726378311164
        ];
        ReadOnlySpan<double> numeratorBelowTwo =
        [
            0.0023873092153412494, 0.0229342658544273, 0.05430422061154502, 0.042228853771971823, 0.01112538134974981,
            0.0008225599628169399, 5.398776377798661E-06, -4.4839231109042693E-08
        ];
        ReadOnlySpan<double> denominatorBelowTwo =
        [
            -7.62939453125E-06, 0.001206554919517492, 0.020257898631812196, 0.07438172852960556, 0.08958835847853176,
            0.03985971337481304, 0.00626652309635617, 0.0002630570156181063
        ];
        ReadOnlySpan<double> numeratorAboveTwo =
        [
            -2.266786438166037, -29.907511646103817, -66.72197991305013, -2.063975725136574, 62.08239808377191,
            33.24858631079838, 5.362058736627363, 0.26453758918914383, 0.0026730135451229087
        ];
        ReadOnlySpan<double> denominatorAboveTwo =
        [
            1.0000000000000002, 25.696574388700785, 123.4678964737532, 189.61325507101878, 113.27059743840893,
            27.704029458859964, 2.6485411594408865, 0.08276042744897276, 0.0004955148084238959
        ];

        // The logarithm is 0 at 1 and at 2, so a factor of each function is the difference to one of these numbers.
        if (x < 1.5)
            return RegisterMath.Multiply(x - 1, GetQuotient(numeratorNearOne, denominatorNearOne, x));

        if (x < 2)
        {
            var product = RegisterMath.Multiply(x, GetQuotient(numeratorBelowTwo, denominatorBelowTwo, x));
            return RegisterMath.Multiply(x - 1, RegisterMath.Multiply(x - 2, product));
        }

        if (x <= 3)
            return RegisterMath.Multiply(x - 2, GetQuotient(numeratorAboveTwo, denominatorAboveTwo, x));

        // The gamma function of the number is a product and the gamma function of a number between 2 and 3.
        var whole = Math.Floor(x);
        var fraction = x - whole;
        var factor = fraction + 2;
        for (var i = 3; i < whole; ++i)
            factor = RegisterMath.Multiply(factor, fraction + i);

        return RegisterMath.Add(ElementaryMath.Log(factor), LogGammaOfCenter(fraction + 2));

        static double GetQuotient(ReadOnlySpan<double> numerator, ReadOnlySpan<double> denominator, double x)
        {
            return RegisterMath.Divide(RegisterMath.GetPolynomial(numerator, x), RegisterMath.GetPolynomial(denominator, x));
        }
    }

    /// <summary>
    /// The natural logarithm of the beta function.
    /// </summary>
    internal static double LogBeta(double a, double b)
    {
        // Stirling's formula. The large terms of the three gamma functions do not cancel out.
        if (a > b)
            (a, b) = (b, a);

        var sum = a + b;
        return XLMath.StirlingError(a) + XLMath.StirlingError(b) - XLMath.StirlingError(sum)
               + a * ElementaryMath.Log(a / sum) + b * XLMath.LogOnePlus(-a / sum)
               + LogSqrt2Pi - (ElementaryMath.Log(a) + XLMath.LogOnePlus(-a / sum)) / 2;
    }

    /// <summary>
    /// The value <c>x*ln(x/mean)+mean-x</c>. It is the main part of the exponent of a distribution.
    /// </summary>
    /// <remarks>
    /// Catherine Loader (2000). Fast and Accurate Computation of Binomial Probabilities.
    /// </remarks>
    internal static double Deviance(double x, double mean)
    {
        var difference = x - mean;
        if (Math.Abs(difference) >= 0.3 * x + 0.3 * mean)
        {
            // The ratio of numbers with very different exponents is out of the range of a double.
            var quotient = x / mean;
            var logarithm = quotient == 0 || double.IsPositiveInfinity(quotient) ? ElementaryMath.Log(x) - ElementaryMath.Log(mean) : ElementaryMath.Log(quotient);
            return x * logarithm - difference;
        }

        // The terms cancel out near the mean, so use the series. The sum of two halves can't be infinite.
        var ratio = difference / 2 / (x / 2 + mean / 2);
        var sum = difference * ratio;
        var term = 2 * x * ratio;

        // Each term is less than 10% of the term before it, so the sum is exact long before the last step.
        for (var i = 3; i < 100; i += 2)
        {
            term *= ratio * ratio;
            var nextSum = sum + term / i;
            if (nextSum == sum)
                break;

            sum = nextSum;
        }

        return sum;
    }

    /// <summary>
    /// The value <c>x^a*y^b/beta(a,b)</c>.
    /// </summary>
    /// <param name="a">The first shape, a number greater than 0.</param>
    /// <param name="b">The second shape, a number greater than 0.</param>
    /// <param name="x">A number from 0 to 1.</param>
    /// <param name="y">The value <c>1-x</c>. It is a parameter, because the difference can lose digits.</param>
    internal static double BetaKernel(double a, double b, double x, double y)
    {
        if (x == 0 || y == 0)
            return 0;

        var sum = a + b;
        var exponent = XLMath.StirlingError(sum) - XLMath.StirlingError(a) - XLMath.StirlingError(b)
                       - Deviance(a, sum * x) - Deviance(b, sum * y);
        return Math.Exp(exponent) * Math.Sqrt(a / sum * b / (2 * Math.PI));
    }

    /// <summary>
    /// The regularized incomplete beta functions. They are the two tails of the beta distribution.
    /// </summary>
    /// <inheritdoc cref="BetaKernel"/>
    internal static (double Lower, double Upper) IncompleteBeta(double a, double b, double x, double y)
    {
        if (x == 0)
            return (0, 1);

        if (y == 0)
            return (1, 0);

        // The continued fraction converges only below the mean. It calculates the tail that is not near 1.
        if (b * x <= a * y)
        {
            var lower = GetLowerTail(a, b, x, y);
            return (lower, 1 - lower);
        }

        var upper = GetLowerTail(b, a, y, x);
        return (1 - upper, upper);

        // The continued fraction BFRAC of Didonato and Morris (1992), Algorithm 708. Unlike other fractions, it loses no
        // digits for large parameters.
        static double GetLowerTail(double a, double b, double x, double y)
        {
            var kernel = BetaKernel(a, b, x, y);
            if (kernel == 0)
                return 0;

            var difference = a * y - b * x;
            var c = 1 + difference;
            var c0 = b / a;
            var c1 = 1 + 1 / a;
            var (p, s) = (1d, a + 1);
            var (numerator0, denominator0) = (0d, 1d);
            var (numerator1, denominator1) = (1d, c / c1);
            var fraction = c1 / c;
            for (var n = 1; n < MaxTerms; ++n)
            {
                var t = n / a;
                var w = n * (b - n) * x;
                var e = a / s;
                var alpha = p * (p + c0) * e * e * (w * x);
                e = (1 + t) / (c1 + t + t);
                var beta = n + w / s + e * (c + n * (1 + y));
                p = 1 + t;
                s += 2;

                var numerator2 = alpha * numerator0 + beta * numerator1;
                var denominator2 = alpha * denominator0 + beta * denominator1;
                var previous = fraction;
                fraction = numerator2 / denominator2;
                if (Math.Abs(fraction - previous) <= 1e-16 * fraction)
                    return Math.Min(1, kernel * fraction);

                if (double.IsNaN(fraction))
                    break;

                // Keep the values small, so they do not overflow.
                (numerator0, denominator0) = (numerator1 / denominator2, denominator1 / denominator2);
                (numerator1, denominator1) = (fraction, 1);
            }

            return double.NaN;
        }
    }

    /// <summary>
    /// The value <c>x/(1-x)</c> for which <see cref="IncompleteBeta"/> gives the probability of a tail. Unlike <c>x</c>, the
    /// ratio has all digits if <c>x</c> is near 1.
    /// </summary>
    /// <param name="a">The first shape, a number greater than 0.</param>
    /// <param name="b">The second shape, a number greater than 0.</param>
    /// <param name="probability">The probability of the tail, a number from 0 to 1.</param>
    /// <param name="isUpper">Is it the probability of the upper tail?</param>
    internal static double InverseIncompleteBeta(double a, double b, double probability, bool isUpper)
    {
        if (probability is 0 or 1)
            return (probability == 0) == isUpper ? double.PositiveInfinity : 0;

        // The smaller tail has more digits. The difference is exact for a probability above 0.5.
        if (probability > 0.5)
        {
            probability = 1 - probability;
            isUpper = !isUpper;
        }

        // The upper tail is the lower tail of the distribution of 1-x.
        if (isUpper)
            return 1 / GetLowerQuantile(b, a, probability);

        return GetLowerQuantile(a, b, probability);

        static double GetLowerQuantile(double a, double b, double probability)
        {
            // The lower tail is less than ratio^a/(a*beta(a,b)).
            var limit = Math.Exp((ElementaryMath.Log(probability) + ElementaryMath.Log(a) + LogBeta(a, b)) / a);
            if (limit < MinNormal && IncompleteBeta(a, b, MinNormal, 1).Lower >= probability)
                return 0;

            // The logarithm of the ratio has almost a normal distribution.
            var z = NormalDistribution.Inverse(probability);
            var start = Math.Max(limit, a / b * Math.Exp(z * Math.Sqrt(1 / a + 1 / b)));
            return FindQuantile(probability, start, ratio =>
            {
                var (x, y) = SplitRatio(ratio);
                return (IncompleteBeta(a, b, x, y).Lower, BetaKernel(a, b, x, y));
            });
        }
    }

    /// <summary>
    /// The values <c>x</c> and <c>1-x</c> for the ratio <c>x/(1-x)</c>.
    /// </summary>
    internal static (double X, double Y) SplitRatio(double ratio)
    {
        return ratio <= 1
            ? (ratio / (1 + ratio), 1 / (1 + ratio))
            : (1 / (1 + 1 / ratio), 1 / ratio / (1 + 1 / ratio));
    }

    /// <summary>
    /// Find the positive value at which the lower tail of a distribution has a probability.
    /// </summary>
    /// <param name="probability">The probability of the tail.</param>
    /// <param name="start">The first value of the search.</param>
    /// <param name="getTail">
    /// Get the probability of the tail at a value, and the density of the distribution of the logarithm of the value.
    /// </param>
    private static double FindQuantile(double probability, double start, Func<double, (double Tail, double Density)> getTail)
    {
        // The method of Newton for the logarithm of the tail as a function of the logarithm of the value. This function
        // is concave for the beta distribution, so the method converges from one side. A step out of the
        // interval that has the result becomes a bisection.
        const int maxSteps = 200;
        var (low, high) = (0d, double.PositiveInfinity);
        var value = Math.Clamp(start, MinNormal, double.MaxValue);
        var previousStep = double.PositiveInfinity;
        for (var i = 0; i < maxSteps; ++i)
        {
            var (tail, density) = getTail(value);
            if (double.IsNaN(tail))
                return double.NaN;

            if (tail == probability)
                return value;

            if (tail < probability)
                low = value;
            else
                high = value;

            var quotient = tail / probability;
            var difference = quotient is > 0 and < double.PositiveInfinity
                ? ElementaryMath.Log(quotient)
                : ElementaryMath.Log(tail) - ElementaryMath.Log(probability);
            var step = difference * (tail / density);
            var next = value * Math.Exp(-step);
            if (next > low && next < high)
            {
                // A step near the result becomes smaller until it has only rounding errors.
                var size = Math.Abs(step);
                if (size < 1e-15 || (size < 1e-8 && size >= previousStep))
                    return next;

                previousStep = size;
            }
            else
            {
                // There is no other number between the limits.
                next = Math.Sqrt(Math.Max(low, double.Epsilon)) * Math.Sqrt(Math.Min(high, double.MaxValue));
                if (next <= low || next >= high)
                    return high < double.PositiveInfinity ? value : high;

                previousStep = double.PositiveInfinity;
            }

            value = next;
        }

        return value;
    }
}
