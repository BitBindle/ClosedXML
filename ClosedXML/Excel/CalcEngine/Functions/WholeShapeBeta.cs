using System;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// The regularized incomplete beta functions for shapes that are whole numbers, with the steps of Excel. They are the tails
/// of the binomial and the negative binomial distribution.
/// </summary>
/// <remarks>
/// <para>
/// Didonato and Morris (1992). Significant Digit Computation of the Incomplete Beta Function Ratios, Algorithm 708. Excel has
/// other limits for the methods, and it uses <see cref="ProbabilityMass.GetBetaDensity"/> for the factor of a tail.
/// </para>
/// <para>
/// A result that is not finite is an error of Excel: infinity is <see cref="XLError.DivisionByZero"/>, and
/// <see cref="double.NaN"/> is <see cref="XLError.NumberInvalid"/>.
/// </para>
/// </remarks>
internal static class WholeShapeBeta
{
    private const double Epsilon = 1d / (1L << 52);

    /// <summary>
    /// The value <c>2^-970</c>. The product of a smaller tail and <see cref="Epsilon"/> has not all digits, so Excel uses zero
    /// for such a tail.
    /// </summary>
    private const double MinTail = 1.0020841800044864E-292;

    /// <summary>
    /// The number that Excel adds to a small first shape.
    /// </summary>
    private const int ShapeSteps = 20;

    /// <summary>
    /// The limit for the finite sum of the second shape.
    /// </summary>
    private const int MaxSumShape = 40;

    /// <summary>
    /// Get the two tails.
    /// </summary>
    /// <param name="a">The first shape, a whole number greater than 0.</param>
    /// <param name="b">The second shape, a whole number greater than 0.</param>
    /// <param name="x">A number from 0 to 1.</param>
    /// <param name="y">The value <c>1-x</c>.</param>
    internal static (double Lower, double Upper) GetTails(double a, double b, double x, double y)
    {
        if (x == 0)
            return (0, 1);

        if (y == 0)
            return (1, 0);

        if (b == 1)
            return GetTailsOfPower(a, x);

        if (a == 1)
            return GetTailsOfFirstUnitShape(b, x);

        // Calculate the tail that is not near 1.
        var sum = RegisterMath.Add(a, b);
        var distance = a >= b
            ? RegisterMath.Subtract(RegisterMath.Multiply(sum, y), b)
            : RegisterMath.Subtract(a, RegisterMath.Multiply(sum, x));
        var isUpper = distance < 0;
        if (isUpper)
            (a, b, x, y) = (b, a, y, x);

        var tail = GetTail(a, b, x, y, Math.Abs(distance));
        if (!double.IsFinite(tail))
            return (tail, tail);

        var complement = RegisterMath.GetComplement(tail);
        return isUpper ? (complement, tail) : (tail, complement);
    }

    /// <summary>
    /// The tails for the second shape 1. The lower tail is <c>x^a</c>.
    /// </summary>
    private static (double Lower, double Upper) GetTailsOfPower(double a, double x)
    {
        const double maxPower = 0.9;
        var exponent = RegisterMath.Multiply(a, ElementaryMath.Log(x));
        if (double.IsInfinity(exponent))
            return (double.NaN, double.NaN);

        if (x <= maxPower)
        {
            var lower = RegisterMath.Exp(exponent);
            return (lower, RegisterMath.GetComplement(lower));
        }

        var upper = -RegisterMath.ExpMinusOne(exponent);
        return (RegisterMath.GetComplement(upper), upper);
    }

    /// <summary>
    /// The tails for the first shape 1. The upper tail is <c>(1-x)^b</c>.
    /// </summary>
    private static (double Lower, double Upper) GetTailsOfFirstUnitShape(double b, double x)
    {
        const double minPower = 0.1;
        if (x < minPower)
        {
            var lower = -RegisterMath.ExpMinusOne(RegisterMath.Multiply(b, RegisterMath.LogOnePlus(-x)));
            return (lower, RegisterMath.GetComplement(lower));
        }

        var exponent = RegisterMath.Multiply(b, ElementaryMath.Log(RegisterMath.Subtract(1, x)));
        if (double.IsInfinity(exponent))
            return (double.NaN, double.NaN);

        var upper = RegisterMath.Exp(exponent);
        return (RegisterMath.GetComplement(upper), upper);
    }

    private static double GetTail(double a, double b, double x, double y, double distance)
    {
        const double maxSeriesProduct = 0.7;
        if (b < MaxSumShape)
        {
            return RegisterMath.Multiply(b, x) <= maxSeriesProduct
                ? GetPowerSeries(a, b, x)
                : GetTailOfSmallSecondShape(a, b, x, y);
        }

        const double minLargeShape = 10_000;
        const double maxRelativeDistance = 0.03;
        var minShape = Math.Min(a, b);
        if (minShape > minLargeShape && distance <= RegisterMath.Multiply(maxRelativeDistance, minShape))
            return GetTailNearMean(a, b, distance);

        return GetContinuedFraction(a, b, x, y);
    }

    /// <summary>
    /// The power series BPSER. It is a finite sum, because the second shape is a whole number.
    /// </summary>
    private static double GetPowerSeries(double a, double b, double x)
    {
        var sum = GetPowerSum(a, b, x);
        var power = RegisterMath.Multiply(a, ElementaryMath.Log(x));
        var exponent = RegisterMath.Subtract(power, GetLogBeta(a, b), out var error);
        var scaled = RegisterMath.Multiply(RegisterMath.Exp(exponent), sum);
        return double.IsSubnormal(scaled) ? 0 : RegisterMath.Multiply(scaled, RegisterMath.Exp(error));
    }

    private static double GetPowerSum(double a, double b, double x)
    {
        var sum = RegisterMath.Divide(1, a);
        var term = 1d;
        for (var i = 1; ; ++i)
        {
            var ratio = RegisterMath.GetComplement(RegisterMath.Divide(b, i));
            term = RegisterMath.Multiply(term, RegisterMath.Multiply(x, ratio));
            var next = RegisterMath.Add(sum, RegisterMath.Divide(term, RegisterMath.Add(a, i)));
            var isDone = next == sum || !double.IsFinite(next) || (i > 1 && Math.Abs(term) < 10 * Epsilon * next);
            sum = next;
            if (isDone)
                return sum;
        }
    }

    /// <summary>
    /// The logarithm of the beta function. Unlike <see cref="SpecialFunctions.LogBeta"/>, it has the steps of Excel.
    /// </summary>
    private static double GetLogBeta(double a, double b)
    {
        const double maxSmallShape = 8;
        var (small, large) = a <= b ? (a, b) : (b, a);
        var sum = RegisterMath.Add(small, large);
        if (small == 1)
            return -ElementaryMath.Log(large);

        if (large <= maxSmallShape)
        {
            var difference = RegisterMath.Subtract(SpecialFunctions.LogGamma(large), SpecialFunctions.LogGamma(sum));
            return RegisterMath.Add(difference, SpecialFunctions.LogGamma(small));
        }

        var stirlingDifference = RegisterMath.Subtract(ProbabilityMass.GetStirlingError(large), ProbabilityMass.GetStirlingError(sum));
        var ratio = RegisterMath.Divide(small, large);
        var logRatio = RegisterMath.LogOnePlus(ratio);
        if (small <= maxSmallShape)
        {
            var result = RegisterMath.Add(SpecialFunctions.LogGamma(small), stirlingDifference);
            result = RegisterMath.Add(result, logRatio / 2);
            result = RegisterMath.Add(result, small);
            result = RegisterMath.Subtract(result, RegisterMath.Multiply(small, ElementaryMath.Log(sum)));
            return RegisterMath.Subtract(result, RegisterMath.Multiply(large, logRatio));
        }

        var smallPart = RegisterMath.Multiply(small, RegisterMath.LogOnePlus(RegisterMath.Divide(large, small)));
        var largePart = RegisterMath.Multiply(large, logRatio);
        var root = ElementaryMath.Log(RegisterMath.Divide(sum, RegisterMath.Multiply(small, large))) / 2;
        var logarithm = RegisterMath.Add(RegisterMath.Subtract(-smallPart, largePart), ProbabilityMass.LogSqrt2Pi);
        logarithm = RegisterMath.Add(RegisterMath.Add(logarithm, root), ProbabilityMass.GetStirlingError(small));
        return RegisterMath.Add(logarithm, stirlingDifference);
    }

    /// <summary>
    /// The tail for a second shape below <see cref="MaxSumShape"/>. A finite sum reduces the second shape to 1.
    /// </summary>
    private static double GetTailOfSmallSecondShape(double a, double b, double x, double y)
    {
        const double maxPower = 0.7;
        const double maxSmallShape = 15;
        var tail = GetShapeSum(1, a, y, x, (int)b - 1);
        if (x <= maxPower)
        {
            // The rest is x^a.
            var power = XLMath.ToZeroIfSubnormal(GetPowerSeries(a, 1, x));
            return power == 0 && tail is > 0 and <= MinTail
                ? AddSmallPower(tail, a, x)
                : XLMath.ToZeroIfSubnormal(RegisterMath.Add(tail, power));
        }

        if (a <= maxSmallShape)
        {
            tail = RegisterMath.Add(tail, GetShapeSum(a, 1, x, y, ShapeSteps));
            a += ShapeSteps;
        }

        // The asymptotic expansion BGRAT has only one term for the shape 1.
        const double maxLogarithm = 0.99;
        var logarithm = x < maxLogarithm ? ElementaryMath.Log(x) : RegisterMath.LogOnePlus(-y);
        var last = RegisterMath.Exp(RegisterMath.Multiply(a, logarithm));
        if (last >= MinTail)
            return RegisterMath.Add(tail, last);

        return tail <= MinTail ? 0 : tail;
    }

    /// <summary>
    /// Add <c>x^a</c> to a tail. Both are so small that Excel adds the numbers times <c>2^970</c>.
    /// </summary>
    private static double AddSmallPower(double tail, double a, double x)
    {
        var logScale = -ElementaryMath.Log(MinTail);
        var scaledTail = RegisterMath.Exp(RegisterMath.Add(ElementaryMath.Log(tail), logScale));
        var power = RegisterMath.Multiply(a, ElementaryMath.Log(x));
        var exponent = RegisterMath.Subtract(power, GetLogBeta(a, 1), out var error);
        exponent = RegisterMath.Add(RegisterMath.Add(exponent, ElementaryMath.Log(GetPowerSum(a, 1, x))), error);
        var scaledPower = RegisterMath.Exp(RegisterMath.Add(exponent, logScale));
        return XLMath.ToZeroIfSubnormal(RegisterMath.Multiply(MinTail, RegisterMath.Add(scaledTail, scaledPower)));
    }

    /// <summary>
    /// The finite sum BUP. It is the difference between the tails for the first shapes <paramref name="a"/> and
    /// <c>a+count</c>.
    /// </summary>
    private static double GetShapeSum(double a, double b, double x, double y, int count)
    {
        var density = XLMath.ToZeroIfSubnormal(GetDensity(a, b, x, y));
        if (!double.IsFinite(density))
            return double.NaN;

        var scale = XLMath.ToZeroIfSubnormal(RegisterMath.Divide(RegisterMath.Multiply(x, y), a));
        var first = XLMath.ToZeroIfSubnormal(RegisterMath.Multiply(scale, density));
        if (count < 2)
            return first;

        Span<double> factors = stackalloc double[MaxSumShape];
        factors = factors[..count];
        factors[0] = 1;
        var sum = RegisterMath.Add(a, b);
        var next = RegisterMath.Add(a, 1);
        for (var i = 1; i < count; ++i)
        {
            var numerator = i == 1 ? sum : RegisterMath.Subtract(RegisterMath.Add(sum, i), 1);
            var denominator = i == 1 ? next : RegisterMath.Subtract(RegisterMath.Add(next, i), 1);
            factors[i] = RegisterMath.Multiply(factors[i - 1], RegisterMath.Divide(numerator, denominator));
        }

        // The terms to the largest one are a polynomial. Excel adds the others from the largest to the smallest.
        const double minComplement = 1E-4;
        var largest = count - 2;
        if (b > 1 && y > minComplement)
        {
            var quotient = RegisterMath.Divide(RegisterMath.Multiply(RegisterMath.Subtract(b, 1), x), y);
            largest = (int)Math.Clamp(RegisterMath.Subtract(quotient, a), 0, largest);
        }

        var result = RegisterMath.GetPolynomial(factors[..(largest + 1)], x);
        var logarithm = ElementaryMath.Log(x);
        for (var i = largest + 1; i < count; ++i)
            result = RegisterMath.Add(result, RegisterMath.Multiply(factors[i], RegisterMath.Exp(RegisterMath.Multiply(i, logarithm))));

        return RegisterMath.Multiply(first, result);
    }

    /// <summary>
    /// The density of the beta distribution. Excel uses the complement near 1, because the difference to 1 loses digits.
    /// </summary>
    private static double GetDensity(double a, double b, double x, double y)
    {
        const double maxX = 0.99;
        return x > maxX ? ProbabilityMass.GetBetaDensity(y, b, a) : ProbabilityMass.GetBetaDensity(x, a, b);
    }

    /// <summary>
    /// The continued fraction BFRAC.
    /// </summary>
    private static double GetContinuedFraction(double a, double b, double x, double y)
    {
        const double maxDifference = 10 * Epsilon;
        const int maxSteps = 10_000;
        var density = GetDensity(a, b, x, y);
        if (!double.IsFinite(density))
            return density;

        var kernel = RegisterMath.Multiply(RegisterMath.Multiply(x, y), density);
        if (!double.IsFinite(kernel))
            return double.NaN;

        var sum = RegisterMath.Add(a, b);
        var c = RegisterMath.Add(1, RegisterMath.Subtract(a, RegisterMath.Multiply(sum, x)));
        var fraction = ContinuedFraction.Start();
        fraction.AddStep(1, RegisterMath.Multiply(RegisterMath.Divide(a, RegisterMath.Add(a, 1)), c));
        for (var i = 1; i < maxSteps && Math.Abs(fraction.Factor - 1) > maxDifference; ++i)
        {
            var shape = RegisterMath.Add(a, i);
            var next = RegisterMath.Add(shape, i);
            var divisor = RegisterMath.Subtract(next, 1);
            var remaining = RegisterMath.Subtract(b, i);
            var factor = RegisterMath.Multiply(
                RegisterMath.Divide(RegisterMath.Subtract(shape, 1), divisor),
                RegisterMath.Divide(RegisterMath.Subtract(RegisterMath.Add(sum, i), 1), divisor));
            factor = RegisterMath.Multiply(RegisterMath.Multiply(factor, i), remaining);
            if (!double.IsFinite(factor))
                return double.NaN;

            var numerator = RegisterMath.Multiply(RegisterMath.Multiply(factor, x), x);
            var part1 = RegisterMath.Divide(RegisterMath.Multiply(RegisterMath.Multiply(i, x), remaining), divisor);
            var part2 = RegisterMath.Multiply(
                RegisterMath.Divide(shape, RegisterMath.Add(next, 1)),
                RegisterMath.Add(c, RegisterMath.Multiply(i, RegisterMath.Add(y, 1))));
            fraction.AddStep(numerator, RegisterMath.Add(RegisterMath.Add(i, part1), part2));
        }

        return RegisterMath.Multiply(kernel, fraction.Value);
    }

    /// <summary>
    /// The asymptotic expansion BASYM for large shapes and a value near the mean.
    /// </summary>
    /// <param name="a">The first shape.</param>
    /// <param name="b">The second shape.</param>
    /// <param name="distance">The value <c>a-(a+b)*x</c>, which is not negative.</param>
    private static double GetTailNearMean(double a, double b, double distance)
    {
        const int maxOrder = 20;
        const double tolerance = 1E-15;
        const double twoDividedBySqrtPi = 1.1283791670955126;
        const double inverseSqrt8 = 0.3535533905932738;

        var part1 = GetLogDifference(XLMath.ToZeroIfSubnormal(-RegisterMath.Divide(distance, a)));
        var part2 = GetLogDifference(XLMath.ToZeroIfSubnormal(RegisterMath.Divide(distance, b)));
        var deviance = RegisterMath.Add(RegisterMath.Multiply(a, part1), RegisterMath.Multiply(b, part2));
        if (double.IsNaN(deviance))
            return double.NaN;

        var exponential = RegisterMath.Exp(-deviance);
        if (exponential == 0)
            return 0;

        var (small, large) = a < b ? (a, b) : (b, a);
        var h = RegisterMath.Divide(small, large);
        var hPlusOne = RegisterMath.Add(1, h);
        var r0 = RegisterMath.Divide(1, hPlusOne);
        var r1 = RegisterMath.Divide(RegisterMath.Subtract(b, a), large);
        var w0 = RegisterMath.Divide(1, RegisterMath.Sqrt(RegisterMath.Multiply(small, hPlusOne)));

        // The names of the values are the names in the publication.
        Span<double> a0 = stackalloc double[maxOrder + 2];
        Span<double> b0 = stackalloc double[maxOrder + 2];
        Span<double> c = stackalloc double[maxOrder + 2];
        Span<double> d = stackalloc double[maxOrder + 2];
        a0[1] = RegisterMath.Multiply(2d / 3, r1);
        c[1] = -a0[1] / 2;
        d[1] = -c[1];

        var z0 = RegisterMath.Sqrt(deviance);
        var tail = ErrorFunction.Erfc(z0);
        var scaledTail = tail == 0 ? 0 : RegisterMath.Multiply(RegisterMath.Exp(RegisterMath.Multiply(z0, z0)), tail);
        var j0 = RegisterMath.Multiply(RegisterMath.Divide(0.5, twoDividedBySqrtPi), scaledTail);
        var j1 = inverseSqrt8;
        var sum = RegisterMath.Add(j0, RegisterMath.Multiply(d[1], RegisterMath.Multiply(w0, j1)));
        var s = 1d;
        var h2 = RegisterMath.Multiply(h, h);
        var hn = 1d;
        var w = w0;
        var evenPower = RegisterMath.Multiply(RegisterMath.Divide(0.5, inverseSqrt8), z0);
        var z2 = 2 * deviance;
        var oddPower = z2;
        for (var n = 2; n <= maxOrder; n += 2)
        {
            hn = RegisterMath.Multiply(h2, hn);
            var even = RegisterMath.Add(1, RegisterMath.Multiply(h, hn));
            a0[n] = RegisterMath.Multiply(2 * r0, RegisterMath.Divide(even, n + 2));
            s = RegisterMath.Add(s, hn);
            a0[n + 1] = RegisterMath.Multiply(2 * r1, RegisterMath.Divide(s, n + 3));
            for (var i = n; i <= n + 1; ++i)
                AddCoefficient(a0, b0, c, d, i);

            j0 = RegisterMath.Add(RegisterMath.Multiply(inverseSqrt8, evenPower), RegisterMath.Multiply(n - 1, j0));
            j1 = RegisterMath.Add(RegisterMath.Multiply(inverseSqrt8, oddPower), RegisterMath.Multiply(n, j1));
            evenPower = RegisterMath.Multiply(z2, evenPower);
            oddPower = RegisterMath.Multiply(z2, oddPower);
            w = RegisterMath.Multiply(w0, w);
            var term0 = RegisterMath.Multiply(d[n], RegisterMath.Multiply(w, j0));
            w = RegisterMath.Multiply(w0, w);
            var term1 = RegisterMath.Multiply(d[n + 1], RegisterMath.Multiply(w, j1));
            sum = RegisterMath.Add(sum, RegisterMath.Add(term0, term1));
            if (Math.Abs(term0) + Math.Abs(term1) <= tolerance * sum)
                break;
        }

        var correction = new RegisterMath.Register(ProbabilityMass.GetStirlingError(a), 0)
            .Add(ProbabilityMass.GetStirlingError(b))
            .Add(-ProbabilityMass.GetStirlingError(RegisterMath.Add(a, b)))
            .High;
        var result = RegisterMath.Multiply(exponential, RegisterMath.Multiply(RegisterMath.Exp(-correction), sum));
        return double.IsNormal(result) ? RegisterMath.Multiply(twoDividedBySqrtPi, result) : 0;

        // Get the factors for the order from the factors for the lower orders.
        static void AddCoefficient(ReadOnlySpan<double> a0, Span<double> b0, Span<double> c, Span<double> d, int order)
        {
            var r = -0.5 * (order + 1);
            b0[1] = RegisterMath.Multiply(r, a0[1]);
            for (var m = 2; m <= order; ++m)
            {
                var sum = 0d;
                for (var j = 1; j < m; ++j)
                {
                    var weight = j * r - (m - j);
                    sum = RegisterMath.Add(sum, RegisterMath.Multiply(RegisterMath.Multiply(weight, a0[j]), b0[m - j]));
                }

                b0[m] = RegisterMath.Add(RegisterMath.Multiply(r, a0[m]), RegisterMath.Divide(sum, m));
            }

            c[order] = RegisterMath.Divide(b0[order], order + 1);
            var products = 0d;
            for (var j = 1; j < order; ++j)
                products = RegisterMath.Add(products, RegisterMath.Multiply(d[order - j], c[j]));

            d[order] = -RegisterMath.Add(products, c[order]);
        }
    }

    /// <summary>
    /// The value of <c>x-ln(1+x)</c> for a number between -0.03 and 0.03. If the terms of the series are too small, it is
    /// <see cref="double.NaN"/>.
    /// </summary>
    private static double GetLogDifference(double x)
    {
        var ratio = RegisterMath.Divide(x, RegisterMath.Add(x, 2));
        var square = RegisterMath.Multiply(ratio, ratio);
        var power = square;
        var sum = 0d;
        for (var i = 3; ; i += 2)
        {
            var next = RegisterMath.Add(sum, RegisterMath.Divide(power, i));
            if (next == sum)
                break;

            sum = next;
            power = RegisterMath.Multiply(power, square);
        }

        if (x != 0 && !double.IsNormal(2 * Epsilon * sum))
            return double.NaN;

        return RegisterMath.Multiply(ratio, RegisterMath.Subtract(x, 2 * sum));
    }
}
