using System;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// The functions that the statistical distributions use: the gamma function, the regularized incomplete gamma and beta
/// functions, and their inverses. A probability in a tail has the same relative accuracy as the other probabilities.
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

    private static readonly double LogSqrt2Pi = Math.Log(2 * Math.PI) / 2;

    /// <summary>
    /// The value of <c>e^x-1</c>. It is also exact for a value that is so small that <c>e^x-1</c> loses digits.
    /// </summary>
    internal static double ExpMinusOne(double x)
    {
        // The quotient removes the rounding error of the power.
        var power = Math.Exp(x);
        if (power == 1)
            return x;

        return Math.Abs(x) > 1 ? power - 1 : (power - 1) * x / Math.Log(power);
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
            var sine = Math.Sin(Math.PI * (x - nearest));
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
    /// The natural logarithm of the gamma function.
    /// </summary>
    /// <param name="x">A number greater than 0.</param>
    internal static double LogGamma(double x)
    {
        if (x >= 2.5)
            return (x - 0.5) * Math.Log(x) - x + LogSqrt2Pi + XLMath.StirlingError(x);

        if (x < 0.5)
            return LogGammaNearTwo(x) - XLMath.LogOnePlus(x) - Math.Log(x);

        // The logarithm is 0 at 1 and at 2. The series keeps the digits near them.
        return x < 1.5
            ? LogGammaNearTwo(x - 1) - XLMath.LogOnePlus(x - 1)
            : LogGammaNearTwo(x - 2);

        // The Taylor series of ln(gamma(2+z)) for z between -0.5 and 0.5. The factors are (-1)^k*(zeta(k)-1)/k.
        static double LogGammaNearTwo(double z)
        {
            ReadOnlySpan<double> factors =
            [
                0.32246703342411322, -0.067352301053198095, 0.020580808427784548, -0.0073855510286739853, 0.0028905103307415233,
                -0.001192753911703261, 0.00050966952474304242, -0.00022315475845357938, 9.9457512781808534e-5, -4.4926236738133142e-5,
                2.0507212775670692e-5, -9.4394882752683959e-6, 4.3748667899074878e-6, -2.0392157538013662e-6, 9.5514121304074198e-7,
                -4.492469198764566e-7, 2.1207184805554666e-7, -1.00432248239681e-7, 4.7698101693639806e-8, -2.2711094608943165e-8,
                1.0838659214896954e-8, -5.1834750419700467e-9, 2.4836745438024783e-9, -1.1921401405860912e-9, 5.731367241678862e-10,
                -2.7595228851242331e-10, 1.3304764374244489e-10, -6.4229645638381e-11, 3.1044247747322273e-11, -1.5021384080754142e-11
            ];
            const double firstFactor = 0.42278433509846714;
            var sum = 0d;
            for (var i = factors.Length - 1; i >= 0; --i)
                sum = sum * z + factors[i];

            return z * (firstFactor + z * sum);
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
               + a * Math.Log(a / sum) + b * XLMath.LogOnePlus(-a / sum)
               + LogSqrt2Pi - (Math.Log(a) + XLMath.LogOnePlus(-a / sum)) / 2;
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
            var logarithm = quotient == 0 || double.IsPositiveInfinity(quotient) ? Math.Log(x) - Math.Log(mean) : Math.Log(quotient);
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
    /// The value <c>x^a*e^-x/gamma(a+1)</c>. For a whole number <paramref name="a"/>, it is the probability of the Poisson
    /// distribution with the mean <paramref name="x"/>.
    /// </summary>
    internal static double GammaKernel(double a, double x)
    {
        if (x == 0)
            return a == 0 ? 1 : 0;

        // The product is exact enough only if each factor is a normal number.
        const double maxFactorial = 170;
        if (a <= maxFactorial)
        {
            var power = Math.Pow(x, a);
            var exponential = Math.Exp(-x);
            if (power is >= MinNormal and <= double.MaxValue && exponential >= MinNormal)
                return power / Gamma(a + 1) * exponential;
        }

        if (a == 0)
            return Math.Exp(-x);

        return Math.Exp(-XLMath.StirlingError(a) - Deviance(a, x) - LogSqrt2Pi) / Math.Sqrt(a);
    }

    /// <summary>
    /// The regularized incomplete gamma functions. They are the two tails of the gamma distribution with a scale of 1.
    /// </summary>
    /// <param name="a">The shape, a number greater than 0.</param>
    /// <param name="x">A number that is 0 or more.</param>
    internal static (double Lower, double Upper) IncompleteGamma(double a, double x)
    {
        if (x == 0)
            return (0, 1);

        if (double.IsPositiveInfinity(x))
            return (1, 0);

        if (a >= 1e8)
            return IncompleteGammaOfLargeShape(a, x);

        // The factor of the smallest shapes is not finite. Then the result has no digits.
        var kernel = GammaKernel(a, x);
        if (!double.IsFinite(kernel))
            return (double.NaN, double.NaN);

        if (x < a + 1)
        {
            // The series has only positive terms.
            var sum = 1d;
            var term = 1d;
            for (var i = 1; i < MaxTerms; ++i)
            {
                term *= x / (a + i);
                sum += term;
                if (term < sum * Epsilon)
                    break;
            }

            var lower = Math.Min(1, kernel * sum);
            return (lower, 1 - lower);
        }

        // The continued fraction does not converge for the largest numbers. The tail is too small for a double.
        if (kernel == 0)
            return (1, 0);

        // The continued fraction of Legendre, calculated with the method of Lentz.
        var b = x + 1 - a;
        var c = double.PositiveInfinity;
        var d = 1 / b;
        var fraction = d;
        for (var i = 1; i < MaxTerms; ++i)
        {
            var numerator = -i * (i - a);
            b += 2;
            d = 1 / (numerator * d + b);
            c = b + numerator / c;
            var factor = c * d;
            fraction *= factor;
            if (Math.Abs(factor - 1) < 1e-16)
                break;
        }

        var upper = Math.Min(1, kernel * a * fraction);
        return (1 - upper, upper);
    }

    /// <summary>
    /// The first two terms of the uniform asymptotic expansion of Temme. The other terms do not change the result for a
    /// shape of 1E+8 or more.
    /// </summary>
    private static (double Lower, double Upper) IncompleteGammaOfLargeShape(double a, double x)
    {
        var deviance = Deviance(a, x);
        var z = Math.CopySign(Math.Sqrt(2 * deviance), x - a);
        var eta = z / Math.Sqrt(a);
        var factor = Math.Abs(eta) < 1e-5
            ? eta / 12 - 1 / 3d
            : a / (x - a) - 1 / eta;
        var correction = Math.Exp(-deviance) / Math.Sqrt(2 * Math.PI * a) * factor;
        return (NormalDistribution.Cumulative(z) - correction, NormalDistribution.Cumulative(-z) + correction);
    }

    /// <summary>
    /// The value for which <see cref="IncompleteGamma"/> gives the probability of a tail.
    /// </summary>
    /// <param name="a">The shape, a number greater than 0.</param>
    /// <param name="probability">The probability of the tail, a number from 0 to 1.</param>
    /// <param name="isUpper">Is it the probability of the upper tail?</param>
    internal static double InverseIncompleteGamma(double a, double probability, bool isUpper)
    {
        if (probability is 0 or 1)
            return (probability == 0) == isUpper ? double.PositiveInfinity : 0;

        // The smaller tail has more digits. The difference is exact for a probability above 0.5.
        if (probability > 0.5)
        {
            probability = 1 - probability;
            isUpper = !isUpper;
        }

        // The transformation of Wilson and Hilferty.
        var z = NormalDistribution.Inverse(probability);
        var root = 1 - 1 / (9 * a) + (isUpper ? -z : z) / (3 * Math.Sqrt(a));
        var start = root > 0 ? a * root * root * root : 0;
        if (!isUpper)
        {
            // The lower tail is less than x^a/gamma(a+1).
            var limit = Math.Exp((Math.Log(probability) + LogGamma(a + 1)) / a);
            if (limit < MinNormal && IncompleteGamma(a, MinNormal).Lower >= probability)
                return 0;

            start = Math.Max(start, limit);
        }

        return FindQuantile(probability, isUpper, start, x =>
        {
            var (lower, upper) = IncompleteGamma(a, x);
            return (isUpper ? upper : lower, a * GammaKernel(a, x));
        });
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
            var limit = Math.Exp((Math.Log(probability) + Math.Log(a) + LogBeta(a, b)) / a);
            if (limit < MinNormal && IncompleteBeta(a, b, MinNormal, 1).Lower >= probability)
                return 0;

            // The logarithm of the ratio has almost a normal distribution.
            var z = NormalDistribution.Inverse(probability);
            var start = Math.Max(limit, a / b * Math.Exp(z * Math.Sqrt(1 / a + 1 / b)));
            return FindQuantile(probability, false, start, ratio =>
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
    /// Find the positive value at which the tail of a distribution has a probability.
    /// </summary>
    /// <param name="probability">The probability of the tail.</param>
    /// <param name="isUpper">Is it the upper tail, which becomes smaller for a larger value?</param>
    /// <param name="start">The first value of the search.</param>
    /// <param name="getTail">
    /// Get the probability of the tail at a value, and the density of the distribution of the logarithm of the value.
    /// </param>
    private static double FindQuantile(double probability, bool isUpper, double start, Func<double, (double Tail, double Density)> getTail)
    {
        // The method of Newton for the logarithm of the tail as a function of the logarithm of the value. This function
        // is concave for the gamma and the beta distribution, so the method converges from one side. A step out of the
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

            if (tail < probability == isUpper)
                high = value;
            else
                low = value;

            var quotient = tail / probability;
            var difference = quotient is > 0 and < double.PositiveInfinity
                ? Math.Log(quotient)
                : Math.Log(tail) - Math.Log(probability);
            var step = difference * (tail / density);
            var next = value * Math.Exp(isUpper ? step : -step);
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
