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
        ce.RegisterFunction("BETADIST", 3, 5, WithDefaults(AdaptLastTwoOptional(BetaDist, 0, 1), 3, 0, 1), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Returns the beta cumulative distribution function
        ce.RegisterFunction("BETA.DIST", 4, 6, WithDefaults(AdaptBetaDist(BetaDist), 4, 0, 1), FutureFlags | FunctionFlags.KeepsSingleValue); // Returns the beta distribution
        ce.RegisterFunction("BETAINV", 3, 5, WithDefaults(AdaptLastTwoOptional(BetaInv, 0, 1), 3, 0, 1), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Returns the inverse of the beta cumulative distribution function
        ce.RegisterFunction("BETA.INV", 3, 5, WithDefaults(AdaptLastTwoOptional(BetaInv, 0, 1), 3, 0, 1), FutureFlags | FunctionFlags.KeepsSingleValue);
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
    private static double GetTwoTailsOfT(double t, double degreesOfFreedom)
    {
        var square = RegisterMath.Multiply(t, t);
        if (double.IsInfinity(square))
            return double.NaN;

        var sum = RegisterMath.Add(degreesOfFreedom, square);
        var x = XLMath.ToZeroIfSubnormal(RegisterMath.Divide(degreesOfFreedom, sum));
        return x == 1 ? 1 : IncompleteBeta.GetTails(degreesOfFreedom / 2, 0.5, x, RegisterMath.Divide(square, sum)).Lower;
    }

    /// <summary>
    /// The two tails of the F distribution.
    /// </summary>
    private static (double Lower, double Upper) GetTailsOfF(double f, double degreesOfFreedom1, double degreesOfFreedom2)
    {
        var product = RegisterMath.Multiply(degreesOfFreedom1, f);
        if (double.IsInfinity(product) || double.IsSubnormal(product))
            return (double.PositiveInfinity, double.PositiveInfinity);

        if (product == 0)
            return (0, 1);

        // Excel calculates the smaller number with the reciprocal of the ratio.
        var isUpper = product > degreesOfFreedom2;
        var ratio = isUpper
            ? RegisterMath.Divide(product, degreesOfFreedom2)
            : RegisterMath.Divide(degreesOfFreedom2, product);
        if (double.IsInfinity(ratio))
            return (double.NaN, double.NaN);

        var divisor = RegisterMath.Add(1, ratio);
        var small = XLMath.ToZeroIfSubnormal(RegisterMath.Divide(1, divisor));
        var large = RegisterMath.Divide(ratio, divisor);
        if (!isUpper)
            return IncompleteBeta.GetTails(degreesOfFreedom1 / 2, degreesOfFreedom2 / 2, small, large);

        var (upper, lower) = IncompleteBeta.GetTails(degreesOfFreedom2 / 2, degreesOfFreedom1 / 2, small, large);
        return (lower, upper);
    }

    private static AnyValue BetaDist(double x, double alpha, double beta, double lowerBound, double upperBound)
    {
        return BetaDist(x, alpha, beta, true, lowerBound, upperBound).ToAnyValue();
    }

    private static ScalarValue BetaDist(double x, double alpha, double beta, bool cumulative, double lowerBound, double upperBound)
    {
        if (!IsBetaShape(alpha) || !IsBetaShape(beta) || x < lowerBound || x > upperBound || lowerBound >= upperBound)
            return XLError.NumberInvalid;

        if (cumulative)
        {
            // Excel does not use the width for a bound.
            if (x == lowerBound)
                return 0;

            if (x == upperBound)
                return 1;
        }
        else if ((x == 0 && alpha <= 1) || (x == 1 && beta <= 1))
        {
            // Excel compares the number itself, also for other bounds.
            return XLError.NumberInvalid;
        }

        var width = RegisterMath.Subtract(upperBound, lowerBound);
        var isInfiniteSum = double.IsInfinity(RegisterMath.Add(alpha, beta));
        if (!double.IsNormal(width))
            return cumulative && isInfiniteSum ? XLError.NumberInvalid : XLError.DivisionByZero;

        var z = XLMath.ToZeroIfSubnormal(RegisterMath.Divide(RegisterMath.Subtract(x, lowerBound), width));
        if (cumulative)
        {
            if (z is 0 or 1 && isInfiniteSum)
                return XLError.NumberInvalid;

            // This tail is a power, and Excel does not change a power that is less than the smallest normal number.
            var tail = IncompleteBeta.GetLowerTail(alpha, beta, z);
            return beta == 1 ? tail : ToResult(tail);
        }

        if (z is 0 or 1)
            return 0;

        // Excel stores the density before the division, so a small width does not give a number for a density without all digits.
        var density = ProbabilityMass.GetBetaDensity(z, alpha, beta);
        return ToResult(double.IsFinite(density)
            ? ToNumber(RegisterMath.Divide(XLMath.ToZeroIfSubnormal(density), width))
            : density);
    }

    private static bool IsBetaShape(double shape) => shape > 0 && !XLMath.IsZeroAsLogical(shape);

    /// <summary>
    /// Excel has the error <see cref="XLError.NumberInvalid"/> for a number that is too large for a double.
    /// </summary>
    private static double ToNumber(double value) => double.IsFinite(value) ? value : double.NaN;

    private static AnyValue BetaInv(double probability, double alpha, double beta, double lowerBound, double upperBound)
    {
        // Excel does not accept the probability 1. Its documentation accepts it.
        if (!IsBetaShape(probability) || !IsBetaShape(alpha) || !IsBetaShape(beta) || lowerBound >= upperBound)
            return XLError.NumberInvalid;

        var x = IncompleteBetaInverse.GetQuantile(probability, alpha, beta);
        if (!double.IsFinite(x))
            return XLError.NumberInvalid;

        var offset = RegisterMath.Multiply(x, RegisterMath.Subtract(upperBound, lowerBound));
        return RegisterMath.Add(lowerBound, XLMath.ToZeroIfSubnormal(offset));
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
        if (alpha is <= 0 or >= 1 || standardDeviation <= 0 || XLMath.IsZeroAsLogical(standardDeviation) || size < 1)
            return XLError.NumberInvalid;

        // Excel rounds the other probability, so a very small alpha has no result.
        var probability = RegisterMath.Subtract(1, alpha / 2);
        if (probability == 1)
            return XLError.NumberInvalid;

        return ToResult(ToNumber(RegisterMath.Multiply(GetStandardError(standardDeviation, size), NormalDistribution.Inverse(probability))));
    }

    private static ScalarValue ConfidenceT(CalcContext ctx, double alpha, double standardDeviation, double size)
    {
        size = Math.Truncate(size);
        if (alpha is <= 0 or >= 1 || standardDeviation <= 0 || XLMath.IsZeroAsLogical(standardDeviation) || size < 1)
            return XLError.NumberInvalid;

        // One value has no standard deviation.
        if (size == 1)
            return XLError.DivisionByZero;

        var quantile = GetUpperQuantileOfT(XLMath.ToZeroIfSubnormal(alpha / 2), size - 1);
        return ToResult(ToNumber(RegisterMath.Multiply(GetStandardError(standardDeviation, size), quantile)));
    }

    private static double GetStandardError(double standardDeviation, double size)
    {
        return XLMath.ToZeroIfSubnormal(RegisterMath.Divide(standardDeviation, RegisterMath.Sqrt(size)));
    }

    private static ScalarValue ExponentialDist(CalcContext ctx, double x, double lambda, bool cumulative)
    {
        if (x < 0 || lambda <= 0 || XLMath.IsZeroAsLogical(lambda))
            return XLError.NumberInvalid;

        // Excel has an error for an exponent that is too large for a double, not the limit of the function.
        var product = XLMath.ToZeroIfSubnormal(RegisterMath.Multiply(lambda, x));
        if (double.IsInfinity(product))
            return XLError.NumberInvalid;

        return ToResult(ToNumber(cumulative
            ? -RegisterMath.ExpMinusOne(-product)
            : RegisterMath.Multiply(lambda, RegisterMath.Exp(-product))));
    }

    private static ScalarValue FUpperTail(CalcContext ctx, double x, double degreesOfFreedom1, double degreesOfFreedom2)
    {
        if (x < 0 || !TryGetDegreesOfF(ref degreesOfFreedom1, ref degreesOfFreedom2))
            return XLError.NumberInvalid;

        return GetTailOfF(GetTailsOfF(x, degreesOfFreedom1, degreesOfFreedom2).Upper, degreesOfFreedom1);
    }

    private static AnyValue FDist(CalcContext ctx, double x, double degreesOfFreedom1, double degreesOfFreedom2, bool cumulative)
    {
        if (x < 0 || !TryGetDegreesOfF(ref degreesOfFreedom1, ref degreesOfFreedom2))
            return XLError.NumberInvalid;

        var result = cumulative
            ? GetTailOfF(GetTailsOfF(x, degreesOfFreedom1, degreesOfFreedom2).Lower, degreesOfFreedom2)
            : ToResult(GetDensityOfF(x, degreesOfFreedom1, degreesOfFreedom2));
        return result.ToAnyValue();
    }

    /// <summary>
    /// Get the result for a tail of the F distribution.
    /// </summary>
    /// <param name="tail">The probability of the tail.</param>
    /// <param name="degreesOfFreedom">The degrees of freedom of the other tail.</param>
    private static ScalarValue GetTailOfF(double tail, double degreesOfFreedom)
    {
        // This tail is a power, and Excel does not change a power that is less than the smallest normal number.
        return degreesOfFreedom == 2 && double.IsFinite(tail) ? tail : ToResult(tail);
    }

    private static double GetDensityOfF(double x, double degreesOfFreedom1, double degreesOfFreedom2)
    {
        var product = RegisterMath.Multiply(degreesOfFreedom1, x);
        if (double.IsInfinity(product))
            return double.NaN;

        if (double.IsSubnormal(x))
            return double.PositiveInfinity;

        if (x == 0)
            return degreesOfFreedom1 < 2 ? double.NaN : degreesOfFreedom1 == 2 ? 1 : 0;

        var a = degreesOfFreedom1 / 2;
        var b = degreesOfFreedom2 / 2;
        var sum = RegisterMath.Add(a, b);
        var logarithm = ElementaryMath.Log(x);
        var isLarge = product > degreesOfFreedom2;
        var power = isLarge ? -RegisterMath.Multiply(b, logarithm) : RegisterMath.Multiply(a, logarithm);
        var (ratio1, ratio2) = isLarge
            ? (RegisterMath.Divide(degreesOfFreedom2, degreesOfFreedom1), RegisterMath.Divide(degreesOfFreedom2, product))
            : (RegisterMath.Divide(degreesOfFreedom1, degreesOfFreedom2), RegisterMath.Divide(product, degreesOfFreedom2));
        var difference = RegisterMath.Subtract(RegisterMath.LogOnePlus(ratio1), RegisterMath.LogOnePlus(ratio2));
        var exponent = RegisterMath.Add(power, RegisterMath.Multiply(sum, difference));

        // The factor is the gamma functions of Stirling's formula. It does not depend on x.
        const double logOfTwoSqrtPi = 1.2655121234846454;
        var (small, large) = a <= b ? (a, b) : (b, a);
        var factor = RegisterMath.Add(
            -ElementaryMath.Log(2 * small) / 2,
            RegisterMath.Multiply(0.5, RegisterMath.LogOnePlus(RegisterMath.Divide(small, large))));
        return ToNumber(ProbabilityMass.GetExponential(
            0,
            [
                ProbabilityMass.GetStirlingError(a), ProbabilityMass.GetStirlingError(b), -ProbabilityMass.GetStirlingError(sum),
                logOfTwoSqrtPi, factor, -exponent
            ],
            x));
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

        // The other bound of the distribution is infinite.
        if (probability == (isUpper ? 0 : 1))
            return XLError.NumberInvalid;

        if (probability is 0 or 1)
            return 0;

        if (probability > 0.5)
        {
            probability = 1 - probability;
            isUpper = !isUpper;
        }

        var (a, b) = isUpper
            ? (degreesOfFreedom2 / 2, degreesOfFreedom1 / 2)
            : (degreesOfFreedom1 / 2, degreesOfFreedom2 / 2);
        var x = IncompleteBetaInverse.GetQuantile(probability, a, b);
        if (!double.IsFinite(x))
            return ToResult(x);

        // The result is the quotient of x and 1-x, times the quotient of the degrees of freedom.
        const double maxLogOnePlus = 0.375;
        var complement = RegisterMath.Subtract(1, x);
        var numerator = complement < maxLogOnePlus ? RegisterMath.LogOnePlus(-complement) : ElementaryMath.Log(x);
        var denominator = RegisterMath.LogOnePlus(-x);
        if (isUpper)
            (numerator, denominator) = (denominator, numerator);

        return ToResult(ToNumber(ProbabilityMass.GetExponential(
            ElementaryMath.Log(degreesOfFreedom2),
            [-numerator, ElementaryMath.Log(degreesOfFreedom1), denominator])));
    }

    private static bool TryGetDegreesOfF(ref double degreesOfFreedom1, ref double degreesOfFreedom2)
    {
        degreesOfFreedom1 = Math.Truncate(degreesOfFreedom1);
        degreesOfFreedom2 = Math.Truncate(degreesOfFreedom2);
        return degreesOfFreedom1 is >= 1 and <= MaxDegreesOfFreedom && degreesOfFreedom2 is >= 1 and <= MaxDegreesOfFreedom;
    }

    private static ScalarValue Gamma(CalcContext ctx, double x)
    {
        return ToResult(GammaFunction.GetValue(x));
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
    internal static ScalarValue ToResult(double value)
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
        var logarithm = NormalDistribution.GetQuantile(probability, mean, standardDeviation);
        return double.IsFinite(logarithm) ? RegisterMath.Exp(logarithm) : XLError.NumberInvalid;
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
        if (standardDeviation <= 0 || XLMath.IsZeroAsLogical(standardDeviation) || x <= 0 || XLMath.IsZeroAsLogical(x))
            return XLError.NumberInvalid;

        var logarithm = ElementaryMath.Log(x);
        if (cumulative)
            return Statistical.GetNormalDist(logarithm, mean, standardDeviation, true);

        // Excel uses zero for a square that is out of the range of a double.
        var logarithmOfDeviation = ElementaryMath.Log(standardDeviation);
        var variance = RegisterMath.Multiply(standardDeviation, standardDeviation);
        var divisor = double.IsNormal(2 * variance) ? 2 * XLMath.ToZeroIfSubnormal(variance) : 0;
        if (divisor == 0)
            return double.IsFinite(GetExponential(0)) ? XLError.DivisionByZero : XLError.NumberInvalid;

        var difference = RegisterMath.Subtract(logarithm, mean);
        var square = XLMath.ToZeroIfSubnormal(RegisterMath.Multiply(difference, difference));
        var exponent = RegisterMath.Divide(square, divisor);
        return ToResult(double.IsFinite(exponent) ? ToNumber(GetExponential(exponent)) : double.NaN);

        // The density is exp(-sum). Excel uses the wrong sign for the digits that the sum does not have.
        double GetExponential(double sum)
        {
            sum = RegisterMath.Subtract(sum, -logarithmOfDeviation, out var error1);
            sum = RegisterMath.Subtract(sum, -ProbabilityMass.LogSqrt2Pi, out var error2);
            sum = RegisterMath.Subtract(sum, -logarithm, out var error3);
            var errors = RegisterMath.Add(RegisterMath.Add(error1, error2), error3);
            return RegisterMath.Multiply(RegisterMath.Exp(-sum), RegisterMath.Exp(errors));
        }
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
        tails = XLMath.ToWholeNumber(tails);
        if (x < 0 || degreesOfFreedom is < 1 or > MaxDegreesOfFreedom || tails is not (1 or 2))
            return XLError.NumberInvalid;

        return ToResult(GetTwoTailsOfT(x, degreesOfFreedom) / 2 * tails);
    }

    private static ScalarValue TDist(CalcContext ctx, double x, double degreesOfFreedom, bool cumulative)
    {
        degreesOfFreedom = Math.Truncate(degreesOfFreedom);
        if (degreesOfFreedom == 0 && !cumulative)
            return XLError.DivisionByZero;

        if (!cumulative)
            return GetDensityOfT(x, degreesOfFreedom);

        // Excel has the upper limit only for the probability, not for the density.
        if (degreesOfFreedom is < 1 or > MaxDegreesOfFreedom)
            return XLError.NumberInvalid;

        return ToResult(GetLowerTailOfT(x, degreesOfFreedom));
    }

    private static ScalarValue GetDensityOfT(double x, double degreesOfFreedom)
    {
        // Excel finds a divisor of 0 before it finds a wrong argument.
        var square = RegisterMath.Multiply(x, x);
        if (double.IsInfinity(square))
            return XLError.NumberInvalid;

        if (degreesOfFreedom == -square)
            return XLError.DivisionByZero;

        if (degreesOfFreedom < 0)
            return XLError.NumberInvalid;

        if (degreesOfFreedom == 1)
        {
            var divisor = RegisterMath.Multiply(Math.PI, RegisterMath.Add(1, square));
            return ToResult(double.IsInfinity(divisor) ? divisor : RegisterMath.Divide(1, divisor));
        }

        // This density is a power, and Excel does not change a power that is less than the smallest normal number.
        if (degreesOfFreedom == 2)
            return RegisterMath.Exp(RegisterMath.Multiply(-1.5, ElementaryMath.Log(RegisterMath.Add(2, square))));

        var half = degreesOfFreedom / 2;
        var mean = (degreesOfFreedom + 1) / 2;
        var exponent = RegisterMath.Subtract(
            RegisterMath.Subtract(ProbabilityMass.GetStirlingError(mean), ProbabilityMass.GetStirlingError(half)),
            ProbabilityMass.GetDeviance(half, mean));
        var ratio = RegisterMath.Divide(square, degreesOfFreedom);
        var sumOfOne = RegisterMath.Add(1, ratio);
        if (ratio < 1)
        {
            var sum = RegisterMath.Add(degreesOfFreedom, square);
            if (double.IsInfinity(sum))
                return XLError.NumberInvalid;

            var deviance = ProbabilityMass.GetDeviance(half, RegisterMath.Multiply(0.5, sum));
            exponent = RegisterMath.Subtract(exponent, RegisterMath.Subtract(RegisterMath.Multiply(0.5, square), deviance));
        }
        else
        {
            exponent = RegisterMath.Subtract(exponent, RegisterMath.Multiply(half, ElementaryMath.Log(sumOfOne)));
        }

        const double reciprocalOfSqrtTwoPi = 0.3989422804014327;
        var factor = RegisterMath.Divide(reciprocalOfSqrtTwoPi, RegisterMath.Sqrt(sumOfOne));
        return ToResult(RegisterMath.Multiply(RegisterMath.Exp(exponent), factor));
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

        return ToResult(GetLowerTailOfT(-x, degreesOfFreedom));
    }

    private static double GetLowerTailOfT(double x, double degreesOfFreedom)
    {
        var tail = GetTwoTailsOfT(Math.Abs(x), degreesOfFreedom) / 2;
        return x > 0 ? RegisterMath.Subtract(1, tail) : tail;
    }

    private static ScalarValue TTwoTailsInv(CalcContext ctx, double probability, double degreesOfFreedom)
    {
        degreesOfFreedom = Math.Truncate(degreesOfFreedom);

        if (degreesOfFreedom is < 1 or > MaxDegreesOfFreedom)
            return XLError.NumberInvalid;

        // Excel has a check only for the half of the probability. Above 1, the result is the one for the other tail.
        return ToResult(GetUpperQuantileOfT(XLMath.ToZeroIfSubnormal(probability / 2), degreesOfFreedom));
    }

    private static ScalarValue TInv(CalcContext ctx, double probability, double degreesOfFreedom)
    {
        degreesOfFreedom = Math.Truncate(degreesOfFreedom);
        if (probability is < 0 or >= 1 || degreesOfFreedom is < 1 or > MaxDegreesOfFreedom)
            return XLError.NumberInvalid;

        if (XLMath.IsZeroAsLogical(probability))
            probability = 0;

        // The smaller tail has more digits.
        return ToResult(probability < 0.5
            ? -GetUpperQuantileOfT(probability, degreesOfFreedom)
            : GetUpperQuantileOfT(1 - probability, degreesOfFreedom));
    }

    /// <summary>
    /// The value for which the upper tail has a probability.
    /// </summary>
    private static double GetUpperQuantileOfT(double probability, double degreesOfFreedom)
    {
        if (probability is < 0 or >= 1)
            return double.NaN;

        if (probability == 0.5)
            return 0;

        if (probability > 0.5)
            return -GetUpperQuantileOfT(1 - probability, degreesOfFreedom);

        if (degreesOfFreedom == 1)
        {
            var angle = XLMath.ToZeroIfSubnormal(RegisterMath.Multiply(Math.PI, probability));
            return angle == 0 ? double.PositiveInfinity : RegisterMath.Divide(1, CircularMath.Tan(angle));
        }

        var tails = XLMath.ToZeroIfSubnormal(2 * probability);
        if (tails == 0)
            return double.NaN;

        // The complement has more digits for a result near 0.
        const double maxTails = 0.9;
        if (tails <= maxTails)
        {
            var x = IncompleteBetaInverse.GetQuantile(tails, degreesOfFreedom / 2, 0.5);
            var ratio = RegisterMath.Subtract(RegisterMath.Divide(1, XLMath.ToZeroIfSubnormal(x)), 1);
            return ToNumber(RegisterMath.Sqrt(RegisterMath.Multiply(degreesOfFreedom, ratio)));
        }

        var y = XLMath.ToZeroIfSubnormal(IncompleteBetaInverse.GetQuantile(1 - tails, 0.5, degreesOfFreedom / 2));
        return ToNumber(RegisterMath.Sqrt(RegisterMath.Divide(RegisterMath.Multiply(degreesOfFreedom, y), RegisterMath.Subtract(1, y))));
    }

    private static AnyValue Weibull(CalcContext ctx, double x, double alpha, double beta, bool cumulative)
    {
        if (x < 0 || alpha <= 0 || beta <= 0 || XLMath.IsZeroAsLogical(alpha) || XLMath.IsZeroAsLogical(beta))
            return XLError.NumberInvalid;

        return (cumulative ? GetWeibullTail(x, alpha, beta) : GetWeibullDensity(x, alpha, beta)).ToAnyValue();
    }

    private static ScalarValue GetWeibullTail(double x, double alpha, double beta)
    {
        // Excel uses zero for a divisor without all digits.
        if (double.IsSubnormal(beta))
            return XLError.DivisionByZero;

        if (x == 0)
            return 0;

        if (!TryGetPowerOfRatio(x, alpha, beta, out var power))
            return XLError.NumberInvalid;

        if (power == 0)
            return 0;

        // Excel does not change the sign of a very small number.
        return -RegisterMath.ExpMinusOne(XLMath.IsZeroAsLogical(power) ? power : -power);
    }

    private static ScalarValue GetWeibullDensity(double x, double alpha, double beta)
    {
        var betaExponent = RegisterMath.Multiply(alpha, ElementaryMath.Log(beta));
        var betaPower = double.IsFinite(betaExponent) ? RegisterMath.Exp(betaExponent) : double.NaN;
        if (!double.IsFinite(betaPower))
            return XLError.NumberInvalid;

        if (double.IsSubnormal(beta))
            return XLError.DivisionByZero;

        betaPower = XLMath.ToZeroIfSubnormal(betaPower);
        var factor = RegisterMath.Divide(alpha, betaPower);
        if (x == 0)
        {
            // Excel has the density 0 at the bound for all shapes.
            if (betaPower == 0)
                return XLError.DivisionByZero;

            if (!double.IsFinite(factor))
                return XLError.NumberInvalid;

            return 0;
        }

        var exponent = RegisterMath.Multiply(RegisterMath.Subtract(alpha, 1), ElementaryMath.Log(x));
        if (betaPower == 0)
        {
            // A power that is too large for a number has priority over the division by 0.
            var ratio = XLMath.ToZeroIfSubnormal(RegisterMath.Divide(x, beta));
            var ratioExponent = RegisterMath.Multiply(alpha, ElementaryMath.Log(ratio));
            return IsOverflow(ratioExponent) || IsOverflow(exponent) ? XLError.NumberInvalid : XLError.DivisionByZero;
        }

        if (!TryGetPowerOfRatio(x, alpha, beta, out var power))
            return XLError.NumberInvalid;

        var product = RegisterMath.Multiply(XLMath.ToZeroIfSubnormal(factor), RegisterMath.Exp(exponent));
        return ToResult(ToNumber(RegisterMath.Multiply(product, RegisterMath.Exp(-power))));

        static bool IsOverflow(double exponent)
        {
            return double.IsFinite(exponent) && double.IsInfinity(RegisterMath.Exp(exponent));
        }
    }

    /// <summary>
    /// Get the power <c>(x/beta)^alpha</c>.
    /// </summary>
    /// <returns>Is the power a number of Excel?</returns>
    private static bool TryGetPowerOfRatio(double x, double alpha, double beta, out double power)
    {
        var ratio = XLMath.ToZeroIfSubnormal(RegisterMath.Divide(x, beta));
        var exponent = RegisterMath.Multiply(alpha, ElementaryMath.Log(ratio));
        power = RegisterMath.Exp(exponent);
        return double.IsFinite(power) && (ratio == 0 || double.IsFinite(exponent));
    }
}
