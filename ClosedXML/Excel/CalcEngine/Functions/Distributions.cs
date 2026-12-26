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

        return SpecialFunctions.IncompleteGamma(degreesOfFreedom / 2, x / 2).Upper;
    }

    private static ScalarValue ChiSquareDist(CalcContext ctx, double x, double degreesOfFreedom, bool cumulative)
    {
        degreesOfFreedom = Math.Truncate(degreesOfFreedom);
        if (degreesOfFreedom is < 1 or > MaxDegreesOfFreedom)
            return XLError.NumberInvalid;

        return GetGammaDist(x, degreesOfFreedom / 2, 2, cumulative);
    }

    private static ScalarValue ChiSquareUpperInv(CalcContext ctx, double probability, double degreesOfFreedom)
    {
        return GetChiSquareInv(probability, degreesOfFreedom, true);
    }

    private static ScalarValue ChiSquareInv(CalcContext ctx, double probability, double degreesOfFreedom)
    {
        return GetChiSquareInv(probability, degreesOfFreedom, false);
    }

    private static ScalarValue GetChiSquareInv(double probability, double degreesOfFreedom, bool isUpper)
    {
        degreesOfFreedom = Math.Truncate(degreesOfFreedom);
        if (probability is < 0 or > 1 || degreesOfFreedom is < 1 or > MaxDegreesOfFreedom)
            return XLError.NumberInvalid;

        return 2 * SpecialFunctions.InverseIncompleteGamma(degreesOfFreedom / 2, probability, isUpper);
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
            : lambda * Math.Exp(exponent);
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
        // Excel has no density for the shape 1 at the bound, but CHISQ.DIST has one for two degrees of freedom.
        if (x == 0 && alpha == 1 && !cumulative)
            return XLError.NumberInvalid;

        return GetGammaDist(x, alpha, beta, cumulative).ToAnyValue();
    }

    private static ScalarValue GetGammaDist(double x, double alpha, double beta, bool cumulative)
    {
        if (x < 0 || alpha <= 0 || beta <= 0)
            return XLError.NumberInvalid;

        if (x == 0)
            return cumulative ? 0 : GetDensityAtBound(alpha, 1 / beta);

        // Excel has an error for a quotient that is too large for a double, not the limit of the function.
        var z = x / beta;
        if (double.IsPositiveInfinity(z))
            return XLError.NumberInvalid;

        if (z < SpecialFunctions.MinNormal)
        {
            // The quotient has no digits. The distribution is z^alpha/gamma(alpha+1) for a small z.
            var logarithm = alpha * (Math.Log(x) - Math.Log(beta));
            return cumulative
                ? Math.Exp(logarithm - SpecialFunctions.LogGamma(alpha + 1))
                : Math.Exp(logarithm - Math.Log(x) - SpecialFunctions.LogGamma(alpha));
        }

        if (cumulative)
            return SpecialFunctions.IncompleteGamma(alpha, z).Lower;

        return alpha * SpecialFunctions.GammaKernel(alpha, z) / z / beta;
    }

    private static ScalarValue GammaInv(CalcContext ctx, double probability, double alpha, double beta)
    {
        if (probability is < 0 or > 1 || alpha <= 0 || beta <= 0)
            return XLError.NumberInvalid;

        var z = SpecialFunctions.InverseIncompleteGamma(alpha, probability, false);
        if (z < SpecialFunctions.MinNormal && probability > 0)
        {
            // The value has no digits without the scale. The distribution is z^alpha/gamma(alpha+1) for a small z.
            return Math.Exp((Math.Log(probability) + SpecialFunctions.LogGamma(alpha + 1)) / alpha + Math.Log(beta));
        }

        return beta * z;
    }

    private static ScalarValue GammaLn(CalcContext ctx, double x)
    {
        if (x <= 0)
            return XLError.NumberInvalid;

        return SpecialFunctions.LogGamma(x);
    }

    private static ScalarValue Gauss(CalcContext ctx, double z)
    {
        // The square of a small value has no digits. The function is linear there.
        if (Math.Abs(z) < 1e-9)
            return z * NormalDistribution.Density(0);

        // The difference between the cumulative distribution and 0.5 loses digits for a small value.
        return Math.CopySign(SpecialFunctions.IncompleteGamma(0.5, z * z / 2).Lower / 2, z);
    }

    private static ScalarValue HypergeometricMass(CalcContext ctx, double sampleSuccesses, double sampleSize, double populationSuccesses, double populationSize)
    {
        return HypergeometricDist(ctx, sampleSuccesses, sampleSize, populationSuccesses, populationSize, false);
    }

    private static ScalarValue HypergeometricDist(CalcContext ctx, double sampleSuccesses, double sampleSize, double populationSuccesses, double populationSize, bool cumulative)
    {
        var x = Math.Truncate(sampleSuccesses);
        var n = Math.Truncate(sampleSize);
        var successes = Math.Truncate(populationSuccesses);
        var size = Math.Truncate(populationSize);
        if (size is <= 0 or >= int.MaxValue || n <= 0 || n > size || successes <= 0 || successes > size)
            return XLError.NumberInvalid;

        var minimum = Math.Max(0, n - (size - successes));
        if (x < minimum || x > Math.Min(n, successes))
            return XLError.NumberInvalid;

        if (!cumulative)
            return GetMass(ctx, x, n, successes, size);

        // Sum only the terms that can change the result. The other terms are more than 40 standard deviations away.
        var mean = n * (successes / size);
        var variance = mean * (1 - successes / size) * (size - n) / Math.Max(1, size - 1);
        var last = Math.Min(x, Math.Ceiling(mean + 40 * (Math.Sqrt(variance) + 1)));
        var sum = 0d;
        for (var i = last; i >= minimum; --i)
        {
            ctx.ThrowIfCancelled();
            var mass = GetMass(ctx, i, n, successes, size);
            sum += mass;

            // The terms decrease below the mean. If the first term is 0, all other terms are 0.
            if (i < mean && mass <= sum * 1e-17)
                break;
        }

        return Math.Min(sum, 1);

        // Catherine Loader (2000). Fast and Accurate Computation of Binomial Probabilities. The probability is a quotient
        // of three probabilities of the binomial distribution.
        static double GetMass(CalcContext ctx, double x, double n, double successes, double size)
        {
            // The other part of the population has the other successes. The ratio of the smaller part is more exact.
            if (n > size / 2)
                (x, n) = (successes - x, size - n);

            var ratio = n / size;
            return Statistical.GetBinomialMass(ctx, x, successes, ratio)
                   * Statistical.GetBinomialMass(ctx, n - x, size - successes, ratio)
                   / Statistical.GetBinomialMass(ctx, n, size, ratio);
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

        var z = (Math.Log(x) - mean) / standardDeviation;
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
        failures = Math.Truncate(failures);
        successes = Math.Truncate(successes);
        if (successProbability is < 0 or > 1 || failures < 0 || successes < 1)
            return XLError.NumberInvalid;

        if (cumulative)
            return SpecialFunctions.IncompleteBeta(successes, failures + 1, successProbability, 1 - successProbability).Lower;

        // Excel has no mass for a probability of 0 or 1. Its documentation accepts them.
        if (successProbability is 0 or 1)
            return XLError.NumberInvalid;

        // The last trial is always a success.
        var trials = failures + successes;
        return Statistical.GetBinomialMass(ctx, successes, trials, successProbability) * (successes / trials);
    }

    private static ScalarValue Phi(CalcContext ctx, double x)
    {
        return XLMath.ToZeroIfSubnormal(NormalDistribution.Density(x));
    }

    private static ScalarValue TTails(CalcContext ctx, double x, double degreesOfFreedom, double tails)
    {
        degreesOfFreedom = Math.Truncate(degreesOfFreedom);
        tails = Math.Truncate(tails);
        if (x < 0 || degreesOfFreedom < 1 || tails is not (1 or 2))
            return XLError.NumberInvalid;

        return GetTwoTailsOfT(x, degreesOfFreedom) / 2 * tails;
    }

    private static ScalarValue TDist(CalcContext ctx, double x, double degreesOfFreedom, bool cumulative)
    {
        degreesOfFreedom = Math.Truncate(degreesOfFreedom);
        if (degreesOfFreedom == 0 && !cumulative)
            return XLError.DivisionByZero;

        if (degreesOfFreedom < 1)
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
        if (degreesOfFreedom < 1)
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
        if (probability is <= 0 or > 1 || degreesOfFreedom < 1)
            return XLError.NumberInvalid;

        return GetTwoTailsOfTInv(probability, degreesOfFreedom);
    }

    private static ScalarValue TInv(CalcContext ctx, double probability, double degreesOfFreedom)
    {
        degreesOfFreedom = Math.Truncate(degreesOfFreedom);
        if (probability is <= 0 or > 1 || degreesOfFreedom < 1)
            return XLError.NumberInvalid;

        return probability < 0.5
            ? -GetTwoTailsOfTInv(2 * probability, degreesOfFreedom)
            : GetTwoTailsOfTInv(2 * (1 - probability), degreesOfFreedom);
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
        var logarithm = alpha * (Math.Log(x) - Math.Log(beta));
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

        return isInRange
            ? alpha / beta * Math.Pow(z, alpha - 1) * exponential
            : alpha * Math.Exp(logarithm - Math.Log(x)) * exponential;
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
