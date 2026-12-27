using System;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// The probabilities of one count and the density of the beta distribution, with the steps of Excel.
/// </summary>
/// <remarks>
/// <para>
/// The method is from Catherine Loader (2000). Fast and Accurate Computation of Binomial Probabilities. The exponent has no
/// large terms that cancel out.
/// </para>
/// <para>
/// A result that is not finite is an error of Excel: infinity is <see cref="XLError.DivisionByZero"/>, and
/// <see cref="double.NaN"/> is <see cref="XLError.NumberInvalid"/>.
/// </para>
/// </remarks>
internal static class ProbabilityMass
{
    /// <summary>
    /// The value of <c>ln(sqrt(2*pi))</c>.
    /// </summary>
    internal const double LogSqrt2Pi = 0.9189385332046728;

    /// <summary>
    /// The probability of <paramref name="x"/> successes in <paramref name="n"/> trials.
    /// </summary>
    /// <param name="x">The number of successes, a whole number.</param>
    /// <param name="n">The number of trials, a whole number.</param>
    /// <param name="p">The probability of a success, between 0 and 1.</param>
    /// <param name="q">The value <c>1-p</c>.</param>
    internal static double GetBinomial(double x, double n, double p, double q)
    {
        if (x == 0)
            return n == 0 ? 1 : RegisterMath.Exp(RegisterMath.Multiply(n, RegisterMath.LogOnePlus(-p)));

        if (x == n)
            return RegisterMath.Exp(RegisterMath.Multiply(n, ElementaryMath.Log(p)));

        if (x < 0 || x > n || XLMath.IsZeroAsLogical(p))
            return 0;

        var remaining = n - x;
        var exponent = GetBinomialExponent(x, n, remaining, p, q);
        return GetExponential(exponent, [-ElementaryMath.Log(n) / 2, ElementaryMath.Log(x) / 2, ElementaryMath.Log(remaining) / 2, LogSqrt2Pi]);
    }

    /// <summary>
    /// The value <c>mean^x*e^-mean/gamma(x+1)</c>. It is the probability of <paramref name="x"/> events of the Poisson
    /// distribution. The gamma distribution uses it for a number that is not whole.
    /// </summary>
    internal static double GetPoisson(double x, double mean)
    {
        if (x == 0)
            return RegisterMath.Exp(-mean);

        if (mean == 0)
            return double.NaN;

        const double maxSmall = 1.1;
        if (x <= maxSmall || mean <= maxSmall)
        {
            var power = RegisterMath.Multiply(x, ElementaryMath.Log(mean));
            return ToResult(RegisterMath.ExpOfDifference(power, mean, SpecialFunctions.LogGamma(RegisterMath.Add(x, 1))));
        }

        var scale = RegisterMath.Multiply(2 * Math.PI, x);
        if (double.IsInfinity(scale))
            return double.PositiveInfinity;

        var deviance = GetDeviance(x, mean);
        if (!double.IsFinite(deviance))
            return deviance;

        var exponent = RegisterMath.Subtract(-GetStirlingError(x), deviance);
        return ToResult(RegisterMath.Divide(RegisterMath.Exp(exponent), RegisterMath.Sqrt(scale)));

        static double ToResult(double value) => double.IsInfinity(value) ? double.NaN : XLMath.ToZeroIfSubnormal(value);
    }

    /// <summary>
    /// The density of the beta distribution.
    /// </summary>
    internal static double GetBetaDensity(double x, double a, double b)
    {
        if (a == 1)
        {
            var power = RegisterMath.Multiply(RegisterMath.Subtract(b, 1), RegisterMath.LogOnePlus(-x));
            return GetExponential(power, [-ElementaryMath.Log(b)]);
        }

        if (b == 1)
        {
            var power = RegisterMath.Multiply(RegisterMath.Subtract(a, 1), ElementaryMath.Log(x));
            return GetExponential(power, [-ElementaryMath.Log(a)]);
        }

        if (a < 1 || b < 1)
        {
            var power = RegisterMath.Multiply(RegisterMath.Subtract(a, 1), ElementaryMath.Log(x));
            var complementPower = RegisterMath.Multiply(RegisterMath.Subtract(b, 1), RegisterMath.LogOnePlus(-x));
            return GetExponential(power, [-complementPower, IncompleteBeta.GetLogBeta(a, b)]);
        }

        // It is the binomial probability of a-1 successes in a+b-2 trials, times a+b-1.
        var successes = RegisterMath.Subtract(a, 1);
        var sum = RegisterMath.Add(a, b);
        var trials = RegisterMath.Subtract(sum, 2);
        if (double.IsInfinity(trials) || trials <= successes)
            return double.NaN;

        var remaining = RegisterMath.Subtract(trials, successes);
        var exponent = GetBinomialExponent(successes, trials, remaining, x, RegisterMath.Subtract(1, x));
        if (!double.IsFinite(exponent))
            return exponent;

        return GetExponential(
            exponent,
            [
                -ElementaryMath.Log(trials) / 2, ElementaryMath.Log(successes) / 2, ElementaryMath.Log(remaining) / 2, LogSqrt2Pi,
                -ElementaryMath.Log(RegisterMath.Subtract(sum, 1))
            ]);
    }

    /// <summary>
    /// The difference between the logarithm of a factorial and Stirling's approximation <c>ln(sqrt(2*pi*n)*(n/e)^n)</c>.
    /// </summary>
    internal static double GetStirlingError(double n)
    {
        // Excel has fewer digits of the values for small whole numbers.
        ReadOnlySpan<double> wholeNumbers =
        [
            0, 0.0810614667953272, 0.0413406959554092, 0.0276779256849983, 0.0207906721037650, 0.0166446911898211,
            0.0138761288230707
        ];
        if (n < wholeNumbers.Length && Math.Floor(n) == n)
            return wholeNumbers[(int)n];

        const double minSeries = 6;
        if (n >= minSeries)
            return GetStirlingSeries(n);

        var sum = GetStep(n);
        for (n = RegisterMath.Add(n, 1); n < minSeries; n = RegisterMath.Add(n, 1))
            sum = RegisterMath.Add(sum, GetStep(n));

        return RegisterMath.Add(sum, GetStirlingSeries(n));

        // The difference between the errors of two consecutive numbers.
        static double GetStep(double n)
        {
            var logarithm = RegisterMath.LogOnePlus(RegisterMath.Divide(1, n));
            return RegisterMath.Subtract(RegisterMath.Multiply(RegisterMath.Add(n, 0.5), logarithm), 1);
        }
    }

    /// <summary>
    /// The asymptotic series of <see cref="GetStirlingError"/>.
    /// </summary>
    internal static double GetStirlingSeries(double n)
    {
        ReadOnlySpan<double> factors =
        [
            1d / 12, -1d / 360, 1d / 1260, -1d / 1680, 1d / 1188, -691d / 360360, 1d / 156, -3617d / 122400, 43867d / 244188,
            -174611d / 125400
        ];
        var reciprocal = RegisterMath.Divide(1, n);
        return RegisterMath.Multiply(reciprocal, RegisterMath.GetPolynomial(factors, RegisterMath.Multiply(reciprocal, reciprocal)));
    }

    private static double GetBinomialExponent(double x, double n, double remaining, double p, double q)
    {
        var deviance1 = GetDeviance(x, RegisterMath.Multiply(n, p));
        var deviance2 = GetDeviance(remaining, RegisterMath.Multiply(n, q));

        // An invalid number has priority over a division by zero.
        if (!double.IsFinite(deviance1) || !double.IsFinite(deviance2))
            return double.IsNaN(deviance1) || double.IsNaN(deviance2) ? double.NaN : double.PositiveInfinity;

        var exponent = RegisterMath.Subtract(GetStirlingError(n), GetStirlingError(x));
        exponent = RegisterMath.Subtract(exponent, deviance1);
        exponent = RegisterMath.Subtract(exponent, GetStirlingError(remaining));
        exponent = RegisterMath.Subtract(exponent, deviance2);
        return double.IsFinite(exponent) ? exponent : double.NaN;
    }

    /// <summary>
    /// The value <c>x*ln(x/mean)+mean-x</c>. It is the main part of the exponent of a distribution.
    /// </summary>
    internal static double GetDeviance(double x, double mean)
    {
        const double maxSeries = 0.2;
        var sum = RegisterMath.Add(x, mean);
        var difference = RegisterMath.Subtract(x, mean);
        var ratio = RegisterMath.Divide(difference, sum);
        if (double.IsFinite(sum) && Math.Abs(ratio) <= maxSeries)
        {
            // The terms cancel out near the mean, so use the series of the logarithm. The sum stays in the register.
            var series = RegisterMath.Add(ratio, RegisterMath.GetInverseTangentTail(ratio));
            var deviance = new RegisterMath.Register(-difference, 0)
                .Add(RegisterMath.Multiply(2 * x, series))
                .Add(-RegisterMath.Multiply(2 * x, ratio))
                .Add(difference)
                .Add(RegisterMath.Multiply(difference, ratio))
                .High;
            return double.IsFinite(deviance) ? deviance : double.NaN;
        }

        if (double.IsInfinity(sum))
            return double.IsInfinity(2 * x) ? double.NaN : double.PositiveInfinity;

        // Excel uses zero for a divisor or a quotient without all digits. Zero has no logarithm.
        var quotient = RegisterMath.Divide(x, mean);
        if (!double.IsNormal(mean) || !double.IsNormal(quotient))
            return double.NaN;

        var result = RegisterMath.Add(RegisterMath.Multiply(x, ElementaryMath.Log(quotient)), RegisterMath.Subtract(mean, x));
        return double.IsFinite(result) ? result : double.NaN;
    }

    /// <summary>
    /// The value of <c>exp(start-terms[0]-terms[1]-...)</c>. A second factor has the digits that the subtractions lose.
    /// </summary>
    /// <param name="start">The number.</param>
    /// <param name="terms">The terms.</param>
    /// <param name="divisor">A divisor of the result. Excel divides the factor for the errors.</param>
    internal static double GetExponential(double start, ReadOnlySpan<double> terms, double divisor = 1)
    {
        var errors = 0d;
        foreach (var term in terms)
        {
            start = RegisterMath.Subtract(start, term, out var error);
            errors = RegisterMath.Add(errors, error);
        }

        return RegisterMath.Multiply(RegisterMath.Exp(start), RegisterMath.Divide(RegisterMath.Exp(errors), divisor));
    }
}
