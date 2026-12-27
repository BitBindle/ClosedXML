using System;
using static ClosedXML.Excel.CalcEngine.Functions.SignatureAdapter;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// The statistical functions for a probability distribution, except the normal, the binomial and the Poisson distribution.
/// </summary>
/// <remarks>
/// A result that is not a finite number, e.g. an infinite density, becomes <c>#NUM!</c> after the call of the function.
/// </remarks>
internal static class Distributions
{
    /// <summary>
    /// Excel doesn't accept more degrees of freedom.
    /// </summary>
    private const double MaxDegreesOfFreedom = 1e10;

    private const FunctionFlags FutureFlags = FunctionFlags.Scalar | FunctionFlags.Future;

    public static void Register(FunctionRegistry ce)
    {
        ce.RegisterFunction("BETADIST", 3, 5, AdaptLastTwoOptional(BetaDist, 0, 1), FunctionFlags.Scalar); // Returns the beta cumulative distribution function
        ce.RegisterFunction("BETA.DIST", 4, 6, AdaptBetaDist(BetaDist), FutureFlags); // Returns the beta distribution
        ce.RegisterFunction("BETAINV", 3, 5, AdaptLastTwoOptional(BetaInv, 0, 1), FunctionFlags.Scalar); // Returns the inverse of the beta cumulative distribution function
        ce.RegisterFunction("BETA.INV", 3, 5, AdaptLastTwoOptional(BetaInv, 0, 1), FutureFlags);
        ce.RegisterFunction("CHIDIST", 2, 2, Adapt(ChiSquareUpperTail), FunctionFlags.Scalar); // Returns the right-tailed probability of the chi-squared distribution
        ce.RegisterFunction("CHISQ.DIST", 3, 3, Adapt(ChiSquareDist), FutureFlags); // Returns the chi-squared distribution
        ce.RegisterFunction("CHISQ.DIST.RT", 2, 2, Adapt(ChiSquareUpperTail), FutureFlags);
        ce.RegisterFunction("CHIINV", 2, 2, Adapt(ChiSquareUpperInv), FunctionFlags.Scalar); // Returns the inverse of the right-tailed probability of the chi-squared distribution
        ce.RegisterFunction("CHISQ.INV", 2, 2, Adapt(ChiSquareInv), FutureFlags); // Returns the inverse of the left-tailed probability of the chi-squared distribution
        ce.RegisterFunction("CHISQ.INV.RT", 2, 2, Adapt(ChiSquareUpperInv), FutureFlags);
        ce.RegisterFunction("CONFIDENCE", 3, 3, Adapt(Confidence), FunctionFlags.Scalar); // Returns the confidence interval for a population mean, with a normal distribution
        ce.RegisterFunction("CONFIDENCE.NORM", 3, 3, Adapt(Confidence), FutureFlags);
        ce.RegisterFunction("CONFIDENCE.T", 3, 3, Adapt(ConfidenceT), FutureFlags); // Returns the confidence interval for a population mean, with a Student's t-distribution
        ce.RegisterFunction("EXPONDIST", 3, 3, Adapt(ExponentialDist), FunctionFlags.Scalar); // Returns the exponential distribution
        ce.RegisterFunction("EXPON.DIST", 3, 3, Adapt(ExponentialDist), FutureFlags);
        ce.RegisterFunction("FDIST", 3, 3, Adapt(FUpperTail), FunctionFlags.Scalar); // Returns the right-tailed F probability distribution
        ce.RegisterFunction("F.DIST", 4, 4, Adapt(FDist), FutureFlags); // Returns the F probability distribution
        ce.RegisterFunction("F.DIST.RT", 3, 3, Adapt(FUpperTail), FutureFlags);
        ce.RegisterFunction("FINV", 3, 3, Adapt(FUpperInv), FunctionFlags.Scalar); // Returns the inverse of the right-tailed F probability distribution
        ce.RegisterFunction("F.INV", 3, 3, Adapt(FInv), FutureFlags); // Returns the inverse of the F probability distribution
        ce.RegisterFunction("F.INV.RT", 3, 3, Adapt(FUpperInv), FutureFlags);
        ce.RegisterFunction("GAMMA", 1, 1, Adapt(Gamma), FutureFlags); // Returns the gamma function value
        ce.RegisterFunction("GAMMADIST", 4, 4, Adapt(GammaDist), FunctionFlags.Scalar); // Returns the gamma distribution
        ce.RegisterFunction("GAMMA.DIST", 4, 4, Adapt(GammaDist), FutureFlags);
        ce.RegisterFunction("GAMMAINV", 3, 3, Adapt(GammaInv), FunctionFlags.Scalar); // Returns the inverse of the gamma cumulative distribution
        ce.RegisterFunction("GAMMA.INV", 3, 3, Adapt(GammaInv), FutureFlags);
        ce.RegisterFunction("GAMMALN", 1, 1, Adapt(GammaLn), FunctionFlags.Scalar); // Returns the natural logarithm of the gamma function
        ce.RegisterFunction("GAMMALN.PRECISE", 1, 1, Adapt(GammaLn), FutureFlags);
        ce.RegisterFunction("GAUSS", 1, 1, Adapt(Gauss), FutureFlags); // Returns 0.5 less than the standard normal cumulative distribution
        ce.RegisterFunction("HYPGEOMDIST", 4, 4, Adapt(HypergeometricMass), FunctionFlags.Scalar); // Returns the probability of the hypergeometric distribution
        ce.RegisterFunction("HYPGEOM.DIST", 5, 5, Adapt(HypergeometricDist), FutureFlags); // Returns the hypergeometric distribution
        ce.RegisterFunction("LOGINV", 3, 3, Adapt(LogNormalInv), FunctionFlags.Scalar); // Returns the inverse of the lognormal cumulative distribution
        ce.RegisterFunction("LOGNORM.INV", 3, 3, Adapt(LogNormalInv), FutureFlags);
        ce.RegisterFunction("LOGNORMDIST", 3, 3, Adapt(LogNormalCumulative), FunctionFlags.Scalar); // Returns the cumulative lognormal distribution
        ce.RegisterFunction("LOGNORM.DIST", 4, 4, Adapt(LogNormalDist), FutureFlags); // Returns the lognormal distribution
        ce.RegisterFunction("NEGBINOMDIST", 3, 3, Adapt(NegativeBinomialMass), FunctionFlags.Scalar); // Returns the probability of the negative binomial distribution
        ce.RegisterFunction("NEGBINOM.DIST", 4, 4, Adapt(NegativeBinomialDist), FutureFlags); // Returns the negative binomial distribution
        ce.RegisterFunction("PHI", 1, 1, Adapt(Phi), FutureFlags); // Returns the value of the density function for a standard normal distribution
        ce.RegisterFunction("TDIST", 3, 3, Adapt(TTails), FunctionFlags.Scalar); // Returns one or two tails of the Student's t-distribution
        ce.RegisterFunction("T.DIST", 3, 3, Adapt(TDist), FutureFlags); // Returns the Student's t-distribution
        ce.RegisterFunction("T.DIST.2T", 2, 2, Adapt(TTwoTails), FutureFlags); // Returns the two tails of the Student's t-distribution
        ce.RegisterFunction("T.DIST.RT", 2, 2, Adapt(TUpperTail), FutureFlags); // Returns the right tail of the Student's t-distribution
        ce.RegisterFunction("TINV", 2, 2, Adapt(TTwoTailsInv), FunctionFlags.Scalar); // Returns the inverse of the two tails of the Student's t-distribution
        ce.RegisterFunction("T.INV", 2, 2, Adapt(TInv), FutureFlags); // Returns the inverse of the Student's t-distribution
        ce.RegisterFunction("T.INV.2T", 2, 2, Adapt(TTwoTailsInv), FutureFlags);
        ce.RegisterFunction("WEIBULL", 4, 4, Adapt(Weibull), FunctionFlags.Scalar); // Returns the Weibull distribution
        ce.RegisterFunction("WEIBULL.DIST", 4, 4, Adapt(Weibull), FutureFlags);
    }

    /// <summary>
    /// The probability of a value that is not between <c>-t</c> and <c>t</c> in the Student's t-distribution.
    /// </summary>
    /// <param name="t">A number that is 0 or more.</param>
    /// <param name="degreesOfFreedom">The degrees of freedom. The number can have a fraction.</param>
    internal static double GetTwoTailsOfT(double t, double degreesOfFreedom)
    {
        // The square of a large value is infinite, but the probability of one degree of freedom is not 0.
        if (degreesOfFreedom == 1)
            return 2 * Math.Atan(1 / t) / Math.PI;

        return GetTailsOfF(t * t, 1, degreesOfFreedom).Upper;
    }

    /// <summary>
    /// The two tails of the F distribution.
    /// </summary>
    internal static (double Lower, double Upper) GetTailsOfF(double f, double degreesOfFreedom1, double degreesOfFreedom2)
    {
        // If the ratio is infinite, x is 1. Then y is the reciprocal of the ratio.
        var ratio = f * (degreesOfFreedom1 / degreesOfFreedom2);
        var (x, y) = double.IsPositiveInfinity(ratio)
            ? (1, 1 / f * (degreesOfFreedom2 / degreesOfFreedom1))
            : SpecialFunctions.SplitRatio(ratio);
        return SpecialFunctions.IncompleteBeta(degreesOfFreedom1 / 2, degreesOfFreedom2 / 2, x, y);
    }

    private static AnyValue BetaDist(double x, double alpha, double beta, double lowerBound, double upperBound)
    {
        return BetaDist(x, alpha, beta, true, lowerBound, upperBound).ToAnyValue();
    }

    private static ScalarValue BetaDist(double x, double alpha, double beta, bool cumulative, double lowerBound, double upperBound)
    {
        if (alpha <= 0 || beta <= 0 || x < lowerBound || x > upperBound || lowerBound == upperBound)
            return XLError.NumberInvalid;

        var width = upperBound - lowerBound;
        if (!double.IsFinite(width))
            return XLError.NumberInvalid;

        var z = (x - lowerBound) / width;
        var complement = (upperBound - x) / width;
        if (cumulative)
            return SpecialFunctions.IncompleteBeta(alpha, beta, z, complement).Lower;

        if (z == 0)
            return GetDensityAtBound(alpha, beta / width);

        if (complement == 0)
            return GetDensityAtBound(beta, alpha / width);

        return SpecialFunctions.BetaKernel(alpha, beta, z, complement) / z / complement / width;
    }

    private static AnyValue BetaInv(double probability, double alpha, double beta, double lowerBound, double upperBound)
    {
        // Excel does not accept the probability 1. Its documentation accepts it.
        if (probability is <= 0 or >= 1 || alpha <= 0 || beta <= 0 || lowerBound >= upperBound)
            return XLError.NumberInvalid;

        // The ratio is infinite at the upper bound.
        var (x, y) = SpecialFunctions.SplitRatio(SpecialFunctions.InverseIncompleteBeta(alpha, beta, probability, false));
        var width = upperBound - lowerBound;
        return x <= 0.5 ? lowerBound + width * x : upperBound - width * y;
    }

    private static ScalarValue ChiSquareUpperTail(CalcContext ctx, double x, double degreesOfFreedom)
    {
        degreesOfFreedom = Math.Truncate(degreesOfFreedom);
        if (x < 0 || degreesOfFreedom is < 1 or > MaxDegreesOfFreedom)
            return XLError.NumberInvalid;

        return GetUpperTailOfChiSquare(x, degreesOfFreedom);
    }

    /// <summary>
    /// The probability of a value that is more than <paramref name="x"/> in the chi-squared distribution.
    /// </summary>
    internal static ScalarValue GetUpperTailOfChiSquare(double x, double degreesOfFreedom)
    {
        // This tail is a power, and Excel does not change a power that is less than the smallest normal number.
        if (degreesOfFreedom == 2)
            return RegisterMath.Exp(-x / 2);

        return degreesOfFreedom == 1
            ? ErrorFunction.Erfc(RegisterMath.Sqrt(x / 2))
            : ToResult(IncompleteGamma.GetTails(degreesOfFreedom / 2, x / 2).Upper);
    }

    private static ScalarValue ChiSquareDist(CalcContext ctx, double x, double degreesOfFreedom, bool cumulative)
    {
        degreesOfFreedom = Math.Truncate(degreesOfFreedom);
        if (degreesOfFreedom is < 1 or > MaxDegreesOfFreedom)
            return XLError.NumberInvalid;

        // GAMMA.DIST has an error for these arguments.
        if (x == 0 && degreesOfFreedom == 2 && !cumulative)
            return 0.5;

        return GetGammaDist(x, degreesOfFreedom / 2, 2, cumulative);
    }

    private static ScalarValue ChiSquareUpperInv(CalcContext ctx, double probability, double degreesOfFreedom)
    {
        // Excel has a limit of the degrees of freedom only for the lower tail.
        degreesOfFreedom = Math.Truncate(degreesOfFreedom);
        if (probability is <= 0 or > 1 || degreesOfFreedom < 1)
            return XLError.NumberInvalid;

        return GetGammaInv(probability, degreesOfFreedom / 2, 2, true);
    }

    private static ScalarValue ChiSquareInv(CalcContext ctx, double probability, double degreesOfFreedom)
    {
        degreesOfFreedom = Math.Truncate(degreesOfFreedom);
        if (probability is < 0 or > 1 || degreesOfFreedom is < 1 or > MaxDegreesOfFreedom)
            return XLError.NumberInvalid;

        return GetGammaInv(probability, degreesOfFreedom / 2, 2, false);
    }

    private static ScalarValue Confidence(CalcContext ctx, double alpha, double standardDeviation, double size)
    {
        size = Math.Truncate(size);
        if (alpha is <= 0 or >= 1 || standardDeviation <= 0 || size < 1)
            return XLError.NumberInvalid;

        return -NormalDistribution.Inverse(alpha / 2) * standardDeviation / Math.Sqrt(size);
    }

    private static ScalarValue ConfidenceT(CalcContext ctx, double alpha, double standardDeviation, double size)
    {
        size = Math.Truncate(size);
        if (alpha is <= 0 or >= 1 || standardDeviation <= 0 || size < 1)
            return XLError.NumberInvalid;

        // One value has no standard deviation.
        if (size == 1)
            return XLError.DivisionByZero;

        return GetTwoTailsOfTInv(alpha, size - 1) * standardDeviation / Math.Sqrt(size);
    }

    private static ScalarValue ExponentialDist(CalcContext ctx, double x, double lambda, bool cumulative)
    {
        if (x < 0 || lambda <= 0)
            return XLError.NumberInvalid;

        // Excel has an error for an exponent that is too large for a double, not the limit of the function.
        var exponent = -lambda * x;
        if (double.IsInfinity(exponent))
            return XLError.NumberInvalid;

        return cumulative
            ? -SpecialFunctions.ExpMinusOne(exponent)
            : XLMath.ToZeroIfSubnormal(lambda * Math.Exp(exponent));
    }

    private static ScalarValue FUpperTail(CalcContext ctx, double x, double degreesOfFreedom1, double degreesOfFreedom2)
    {
        if (x < 0 || !TryGetDegreesOfF(ref degreesOfFreedom1, ref degreesOfFreedom2))
            return XLError.NumberInvalid;

        return GetTailsOfF(x, degreesOfFreedom1, degreesOfFreedom2).Upper;
    }

    private static AnyValue FDist(CalcContext ctx, double x, double degreesOfFreedom1, double degreesOfFreedom2, bool cumulative)
    {
        if (x < 0 || !TryGetDegreesOfF(ref degreesOfFreedom1, ref degreesOfFreedom2))
            return XLError.NumberInvalid;

        if (cumulative)
            return GetTailsOfF(x, degreesOfFreedom1, degreesOfFreedom2).Lower;

        if (x == 0)
            return GetDensityAtBound(degreesOfFreedom1 / 2, 1);

        var ratio = x * (degreesOfFreedom1 / degreesOfFreedom2);
        var (z, complement) = SpecialFunctions.SplitRatio(ratio);
        return SpecialFunctions.BetaKernel(degreesOfFreedom1 / 2, degreesOfFreedom2 / 2, z, complement) / x;
    }

    private static ScalarValue FUpperInv(CalcContext ctx, double probability, double degreesOfFreedom1, double degreesOfFreedom2)
    {
        return GetFInv(probability, degreesOfFreedom1, degreesOfFreedom2, true);
    }

    private static ScalarValue FInv(CalcContext ctx, double probability, double degreesOfFreedom1, double degreesOfFreedom2)
    {
        return GetFInv(probability, degreesOfFreedom1, degreesOfFreedom2, false);
    }

    private static ScalarValue GetFInv(double probability, double degreesOfFreedom1, double degreesOfFreedom2, bool isUpper)
    {
        if (probability is < 0 or > 1 || !TryGetDegreesOfF(ref degreesOfFreedom1, ref degreesOfFreedom2))
            return XLError.NumberInvalid;

        var ratio = SpecialFunctions.InverseIncompleteBeta(degreesOfFreedom1 / 2, degreesOfFreedom2 / 2, probability, isUpper);
        return ratio * (degreesOfFreedom2 / degreesOfFreedom1);
    }

    private static bool TryGetDegreesOfF(ref double degreesOfFreedom1, ref double degreesOfFreedom2)
    {
        degreesOfFreedom1 = Math.Truncate(degreesOfFreedom1);
        degreesOfFreedom2 = Math.Truncate(degreesOfFreedom2);
        return degreesOfFreedom1 is >= 1 and < MaxDegreesOfFreedom && degreesOfFreedom2 is >= 1 and < MaxDegreesOfFreedom;
    }

    private static ScalarValue Gamma(CalcContext ctx, double x)
    {
        return SpecialFunctions.Gamma(x);
    }

    private static AnyValue GammaDist(CalcContext ctx, double x, double alpha, double beta, bool cumulative)
    {
        return GetGammaDist(x, alpha, beta, cumulative).ToAnyValue();
    }

    private static ScalarValue GetGammaDist(double x, double alpha, double beta, bool cumulative)
    {
        if (x < 0 || alpha <= 0 || beta <= 0 || XLMath.IsZeroAsLogical(alpha) || XLMath.IsZeroAsLogical(beta))
            return XLError.NumberInvalid;

        // Excel uses zero for a divisor or a quotient without all digits.
        if (cumulative)
        {
            if (double.IsSubnormal(beta))
                return XLError.DivisionByZero;

            var z = XLMath.ToZeroIfSubnormal(RegisterMath.Divide(x, beta));
            if (double.IsInfinity(z))
                return XLError.NumberInvalid;

            return alpha == 0.5
                ? ErrorFunction.Erf(RegisterMath.Sqrt(z))
                : ToResult(IncompleteGamma.GetTails(alpha, z).Lower);
        }

        if (x == 0)
        {
            if (alpha <= 1)
                return XLError.NumberInvalid;

            if (double.IsSubnormal(beta))
                return XLError.DivisionByZero;

            return 0;
        }

        if (double.IsSubnormal(x))
            return XLError.DivisionByZero;

        var scale = RegisterMath.Divide(alpha, x);
        var quotient = XLMath.ToZeroIfSubnormal(RegisterMath.Divide(x, beta));
        if (double.IsSubnormal(beta) || double.IsInfinity(scale) || double.IsInfinity(quotient))
            return XLError.NumberInvalid;

        var mass = ProbabilityMass.GetPoisson(alpha, quotient);
        if (double.IsInfinity(mass))
            return XLError.DivisionByZero;

        var density = RegisterMath.Multiply(mass, scale);
        return double.IsFinite(density) ? XLMath.ToZeroIfSubnormal(density) : XLError.NumberInvalid;
    }

    /// <summary>
    /// Get the result of a function that uses infinity for a division by zero. Excel uses zero for a number that is less than
    /// the smallest normal number.
    /// </summary>
    private static ScalarValue ToResult(double value)
    {
        if (double.IsNaN(value))
            return XLError.NumberInvalid;

        return double.IsInfinity(value) ? XLError.DivisionByZero : XLMath.ToZeroIfSubnormal(value);
    }

    private static ScalarValue GammaInv(CalcContext ctx, double probability, double alpha, double beta)
    {
        if (probability is < 0 or > 1 || alpha <= 0 || beta <= 0)
            return XLError.NumberInvalid;

        return GetGammaInv(probability, alpha, beta, false);
    }

    private static ScalarValue GetGammaInv(double probability, double alpha, double beta, bool isUpper)
    {
        // The value for the lower probability 0.
        if (probability == (isUpper ? 1 : 0))
            return 0;

        var quantile = IncompleteGamma.GetQuantile(alpha, probability, isUpper, beta);
        if (!double.IsFinite(quantile))
            return ToResult(quantile);

        var result = RegisterMath.Multiply(beta, quantile);
        return double.IsFinite(result) ? XLMath.ToZeroIfSubnormal(result) : XLError.NumberInvalid;
    }

    private static ScalarValue GammaLn(CalcContext ctx, double x)
    {
        // Excel uses zero for a number without all digits.
        if (x <= 0 || double.IsSubnormal(x))
            return XLError.NumberInvalid;

        return SpecialFunctions.LogGamma(x);
    }

    private static ScalarValue Gauss(CalcContext ctx, double z)
    {
        const double maxDirect = 1E-15;
        if (Math.Abs(z) > maxDirect)
            return RegisterMath.Subtract(NormalDistribution.Cumulative(z), 0.5);

        // The difference has no digits for a small value.
        return XLMath.ToZeroIfSubnormal(ErrorFunction.Erf(RegisterMath.Multiply(z, NormalDistribution.InverseSqrt2)) / 2);
    }

    private static ScalarValue HypergeometricMass(CalcContext ctx, double sampleSuccesses, double sampleSize, double populationSuccesses, double populationSize)
    {
        return HypergeometricDist(ctx, sampleSuccesses, sampleSize, populationSuccesses, populationSize, false);
    }

    private static ScalarValue HypergeometricDist(CalcContext ctx, double sampleSuccesses, double sampleSize, double populationSuccesses, double populationSize, bool cumulative)
    {
        if (sampleSuccesses < 0 || sampleSize < 0 || populationSuccesses < 0 || populationSize < 0)
            return XLError.NumberInvalid;

        var x = Math.Truncate(sampleSuccesses);
        var n = Math.Truncate(sampleSize);
        var successes = Math.Truncate(populationSuccesses);
        var size = Math.Truncate(populationSize);
        if (x >= int.MaxValue || size >= int.MaxValue || n > size || successes > size)
            return XLError.NumberInvalid;

        if (!cumulative)
            return ToResult(GetMass(x, n, successes, size));

        if (x > Math.Min(n, successes))
            return 1;

        // Excel calculates the tail that is not near 1. The products are exact, because each factor has 31 bits.
        return ToResult((long)x * (long)size <= (long)n * (long)successes
            ? GetLowerTail(ctx, x, n, successes, size)
            : RegisterMath.Subtract(1, GetLowerTail(ctx, n - x - 1, n, size - successes, size)));

        // Catherine Loader (2000). Fast and Accurate Computation of Binomial Probabilities. The probability is a quotient
        // of three probabilities of the binomial distribution.
        static double GetMass(double x, double n, double successes, double size)
        {
            if (x < 0 || x > n || x > successes || n - x > size - successes)
                return 0;

            if (n == 0 || n == size)
                return 1;

            var (divisor, p) = GetDivisor(n, size, Math.Max(x, n - x));
            if (divisor == 0)
                (divisor, p) = GetDivisor(n, size, n);

            if (divisor == 0)
                return 0;

            var q = RegisterMath.Subtract(1, p);
            var successMass = XLMath.ToZeroIfSubnormal(ProbabilityMass.GetBinomial(x, successes, p, q));
            var failureMass = XLMath.ToZeroIfSubnormal(ProbabilityMass.GetBinomial(n - x, size - successes, p, q));
            return RegisterMath.Multiply(RegisterMath.Divide(successMass, divisor), failureMass);
        }

        static (double Mass, double Probability) GetDivisor(double n, double size, double count)
        {
            var p = RegisterMath.Divide(count, size);
            return (XLMath.ToZeroIfSubnormal(ProbabilityMass.GetBinomial(n, size, p, RegisterMath.Subtract(1, p))), p);
        }

        // Each term is a factor times the next larger term.
        static double GetLowerTail(CalcContext ctx, double x, double n, double successes, double size)
        {
            var mass = GetMass(x, n, successes, size);
            if (mass == 0)
                return 0;

            var minimum = Math.Max(0, n + successes - size);
            var weight = 1d;
            var sum = 0d;
            for (; x > minimum; --x)
            {
                ctx.ThrowIfCancelled();
                var numerator = RegisterMath.Multiply(x, size - successes - n + x);
                var denominator = RegisterMath.Multiply(successes - x + 1, n - x + 1);
                weight = RegisterMath.Multiply(weight, RegisterMath.Divide(numerator, denominator));
                var next = RegisterMath.Add(sum, weight);
                if (next == sum)
                    break;

                sum = next;
            }

            return Math.Min(1, RegisterMath.Multiply(mass, RegisterMath.Add(1, sum)));
        }
    }

    private static ScalarValue LogNormalInv(CalcContext ctx, double probability, double mean, double standardDeviation)
    {
        if (probability is <= 0 or >= 1 || standardDeviation <= 0)
            return XLError.NumberInvalid;

        return Math.Exp(mean + standardDeviation * NormalDistribution.Inverse(probability));
    }

    private static ScalarValue LogNormalCumulative(CalcContext ctx, double x, double mean, double standardDeviation)
    {
        return GetLogNormalDist(x, mean, standardDeviation, true);
    }

    private static AnyValue LogNormalDist(CalcContext ctx, double x, double mean, double standardDeviation, bool cumulative)
    {
        return GetLogNormalDist(x, mean, standardDeviation, cumulative).ToAnyValue();
    }

    private static ScalarValue GetLogNormalDist(double x, double mean, double standardDeviation, bool cumulative)
    {
        if (x <= 0 || standardDeviation <= 0)
            return XLError.NumberInvalid;

        var z = (ElementaryMath.Log(x) - mean) / standardDeviation;
        return cumulative
            ? NormalDistribution.Cumulative(z)
            : NormalDistribution.Density(z) / x / standardDeviation;
    }

    private static ScalarValue NegativeBinomialMass(CalcContext ctx, double failures, double successes, double successProbability)
    {
        return GetNegativeBinomialDist(ctx, failures, successes, successProbability, false);
    }

    private static AnyValue NegativeBinomialDist(CalcContext ctx, double failures, double successes, double successProbability, bool cumulative)
    {
        return GetNegativeBinomialDist(ctx, failures, successes, successProbability, cumulative).ToAnyValue();
    }

    private static ScalarValue GetNegativeBinomialDist(CalcContext ctx, double failures, double successes, double successProbability, bool cumulative)
    {
        if (failures < 0 || successProbability is <= 0 or >= 1)
            return XLError.NumberInvalid;

        failures = Math.Truncate(failures);
        successes = Math.Truncate(successes);
        if (successes < 1)
            return XLError.NumberInvalid;

        // This probability is a power, and Excel does not change a power that is less than the smallest normal number.
        if (failures == 0)
        {
            var exponent = RegisterMath.Multiply(successes, ElementaryMath.Log(successProbability));
            return double.IsInfinity(exponent) ? XLError.NumberInvalid : RegisterMath.Exp(exponent);
        }

        var secondShape = RegisterMath.Add(failures, 1);
        if (cumulative)
        {
            var complement = RegisterMath.Subtract(1, successProbability);
            return ToResult(IncompleteBeta.GetTails(successes, secondShape, successProbability, complement).Lower);
        }

        var trials = RegisterMath.Add(successes, failures);
        if (double.IsInfinity(trials))
            return XLError.DivisionByZero;

        var density = ProbabilityMass.GetBetaDensity(successProbability, successes, secondShape);
        var factor = XLMath.ToZeroIfSubnormal(RegisterMath.Divide(successProbability, trials));
        return ToResult(double.IsFinite(density) ? RegisterMath.Multiply(density, factor) : density);
    }

    private static ScalarValue Phi(CalcContext ctx, double x)
    {
        return GetNormalDensity(x);
    }

    /// <summary>
    /// The density of the standard normal distribution. Excel has an error for a square that is too large for a double, not
    /// the limit of the function.
    /// </summary>
    internal static ScalarValue GetNormalDensity(double z)
    {
        return double.IsInfinity(z * z) ? XLError.NumberInvalid : NormalDistribution.Density(z);
    }

    private static ScalarValue TTails(CalcContext ctx, double x, double degreesOfFreedom, double tails)
    {
        degreesOfFreedom = Math.Truncate(degreesOfFreedom);
        tails = Math.Truncate(tails);
        if (x < 0 || degreesOfFreedom is < 1 or > MaxDegreesOfFreedom || tails is not (1 or 2))
            return XLError.NumberInvalid;

        return GetTwoTailsOfT(x, degreesOfFreedom) / 2 * tails;
    }

    private static ScalarValue TDist(CalcContext ctx, double x, double degreesOfFreedom, bool cumulative)
    {
        degreesOfFreedom = Math.Truncate(degreesOfFreedom);
        if (degreesOfFreedom == 0 && !cumulative)
            return XLError.DivisionByZero;

        // Excel has the upper limit only for the probability, not for the density.
        if (degreesOfFreedom < 1 || (cumulative && degreesOfFreedom > MaxDegreesOfFreedom))
            return XLError.NumberInvalid;

        if (cumulative)
            return GetLowerTailOfT(x, degreesOfFreedom);

        // The density is 0 if the square is infinite.
        var square = x / degreesOfFreedom * x;
        if (double.IsPositiveInfinity(square))
            return 0;

        var exponent = -(degreesOfFreedom + 1) / 2 * XLMath.LogOnePlus(square);
        return Math.Exp(exponent - SpecialFunctions.LogBeta(0.5, degreesOfFreedom / 2)) / Math.Sqrt(degreesOfFreedom);
    }

    private static ScalarValue TTwoTails(CalcContext ctx, double x, double degreesOfFreedom)
    {
        return TTails(ctx, x, degreesOfFreedom, 2);
    }

    private static ScalarValue TUpperTail(CalcContext ctx, double x, double degreesOfFreedom)
    {
        degreesOfFreedom = Math.Truncate(degreesOfFreedom);
        if (degreesOfFreedom is < 1 or > MaxDegreesOfFreedom)
            return XLError.NumberInvalid;

        return GetLowerTailOfT(-x, degreesOfFreedom);
    }

    private static double GetLowerTailOfT(double x, double degreesOfFreedom)
    {
        var tail = GetTwoTailsOfT(Math.Abs(x), degreesOfFreedom) / 2;
        return x > 0 ? 1 - tail : tail;
    }

    private static ScalarValue TTwoTailsInv(CalcContext ctx, double probability, double degreesOfFreedom)
    {
        degreesOfFreedom = Math.Truncate(degreesOfFreedom);

        // Excel has a check only for the half of the probability. Above 1, the result is the one for the other tail.
        if (probability is < 0 or >= 2 || degreesOfFreedom is < 1 or > MaxDegreesOfFreedom)
            return XLError.NumberInvalid;

        if (XLMath.ToZeroIfSubnormal(probability / 2) == 0)
            return GetTInvOfZero(degreesOfFreedom);

        return probability > 1
            ? -GetTwoTailsOfTInv(2 - probability, degreesOfFreedom)
            : GetTwoTailsOfTInv(probability, degreesOfFreedom);
    }

    private static ScalarValue TInv(CalcContext ctx, double probability, double degreesOfFreedom)
    {
        degreesOfFreedom = Math.Truncate(degreesOfFreedom);
        if (probability is < 0 or >= 1 || degreesOfFreedom is < 1 or > MaxDegreesOfFreedom)
            return XLError.NumberInvalid;

        // Excel uses zero for a product without all digits. The product is an angle or the probability of two tails.
        if (XLMath.ToZeroIfSubnormal(probability * (degreesOfFreedom == 1 ? Math.PI : 2)) == 0)
            return GetTInvOfZero(degreesOfFreedom);

        return probability < 0.5
            ? -GetTwoTailsOfTInv(2 * probability, degreesOfFreedom)
            : GetTwoTailsOfTInv(2 * (1 - probability), degreesOfFreedom);
    }

    /// <summary>
    /// The inverse of the probability 0. Excel divides by the tangent only for one degree of freedom.
    /// </summary>
    private static XLError GetTInvOfZero(double degreesOfFreedom)
    {
        return degreesOfFreedom == 1 ? XLError.DivisionByZero : XLError.NumberInvalid;
    }

    /// <summary>
    /// The value for which <see cref="GetTwoTailsOfT"/> gives the probability.
    /// </summary>
    private static double GetTwoTailsOfTInv(double probability, double degreesOfFreedom)
    {
        // The square of the value can be infinite only for one degree of freedom.
        if (degreesOfFreedom == 1)
        {
            return probability > 0.5
                ? Math.Tan(Math.PI * (1 - probability) / 2)
                : 1 / Math.Tan(Math.PI * probability / 2);
        }

        return Math.Sqrt(degreesOfFreedom * SpecialFunctions.InverseIncompleteBeta(0.5, degreesOfFreedom / 2, probability, true));
    }

    private static AnyValue Weibull(CalcContext ctx, double x, double alpha, double beta, bool cumulative)
    {
        if (x < 0 || alpha <= 0 || beta <= 0)
            return XLError.NumberInvalid;

        // The density for the shape 1 is 1/beta at the bound, but Excel returns 0.
        if (x == 0)
            return cumulative || alpha == 1 ? 0 : GetDensityAtBound(alpha, 1 / beta);

        // If the quotient is out of the range of a double, its logarithm still has digits.
        var z = x / beta;
        var isInRange = z >= SpecialFunctions.MinNormal && double.IsFinite(z);
        var logarithm = alpha * (ElementaryMath.Log(x) - ElementaryMath.Log(beta));
        var power = isInRange ? Math.Pow(z, alpha) : Math.Exp(logarithm);
        // Excel has an error for a power that is too large for a double, not the limit of the function.
        if (double.IsPositiveInfinity(power))
            return XLError.NumberInvalid;

        if (cumulative)
            return -SpecialFunctions.ExpMinusOne(-power);

        // The other factors can be infinite.
        var exponential = Math.Exp(-power);
        if (exponential == 0)
            return 0;

        return XLMath.ToZeroIfSubnormal(isInRange
            ? alpha / beta * Math.Pow(z, alpha - 1) * exponential
            : alpha * Math.Exp(logarithm - ElementaryMath.Log(x)) * exponential);
    }

    /// <summary>
    /// The density of a gamma or beta distribution at a bound.
    /// </summary>
    /// <param name="shape">The shape for this bound.</param>
    /// <param name="density">The density for the shape 1.</param>
    private static double GetDensityAtBound(double shape, double density)
    {
        return shape switch
        {
            < 1 => double.PositiveInfinity,
            1 => density,
            _ => 0
        };
    }
}
