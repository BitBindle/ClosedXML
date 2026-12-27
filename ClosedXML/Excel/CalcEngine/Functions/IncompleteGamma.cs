using System;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// The regularized incomplete gamma functions with the steps of Excel. They are the two tails of the gamma distribution with
/// a scale of 1.
/// </summary>
/// <remarks>
/// <para>
/// Didonato and Morris (1986). Computation of the Incomplete Gamma Function Ratios and their Inverse, Algorithm 654. Excel has
/// other limits for the methods.
/// </para>
/// <para>
/// A result that is not finite is an error of Excel: infinity is <see cref="XLError.DivisionByZero"/>, and
/// <see cref="double.NaN"/> is <see cref="XLError.NumberInvalid"/>.
/// </para>
/// </remarks>
internal static class IncompleteGamma
{
    /// <summary>
    /// The limit for a term that does not change a sum.
    /// </summary>
    private const double Epsilon = 1d / (1L << 52);

    /// <summary>
    /// The limit of a continued fraction. It has less than 1000 steps if the kernel is not zero.
    /// </summary>
    private const int MaxSteps = 10_000;

    /// <summary>
    /// Get the two tails.
    /// </summary>
    /// <param name="a">The shape, a number greater than 0.</param>
    /// <param name="x">A number that is 0 or more.</param>
    internal static (double Lower, double Upper) GetTails(double a, double x)
    {
        const double minContinuedFraction = 1.1;
        if (x == 0)
            return (0, 1);

        if (a == 1)
            return (-RegisterMath.ExpMinusOne(-x), RegisterMath.Exp(-x));

        if (a < 1 && x < minContinuedFraction)
        {
            const double centerLimit = 0.5;
            const double maxDifference = 0.25;
            var logPower = XLMath.ToZeroIfSubnormal(RegisterMath.Multiply(a, ElementaryMath.Log(x)));
            var isSmall = x <= centerLimit ? logPower >= -ElementaryMath.Log(2) : RegisterMath.Subtract(a, x) <= maxDifference;
            return isSmall ? GetTailsOfSmallShape(a, x, logPower) : GetLowerFraction(a, x, ProbabilityMass.GetPoisson(a, x));
        }

        const double maxMediumShape = 20;
        const double maxFiniteSum = 30;
        if (a > 1 && a <= maxMediumShape && x > a && x <= maxFiniteSum)
        {
            if (Math.Floor(a) == a)
                return FromUpper(GetUpperTailOfWholeShape((int)a, x));

            if (Math.Floor(2 * a) == 2 * a)
                return FromUpper(GetUpperTailOfHalfShape((int)a, x));
        }

        var ratio = RegisterMath.Divide(x, a);
        if (a > maxMediumShape && ratio is > 0.7 and < 1.3)
            return GetTailsNearMean(a, x);

        var kernel = ProbabilityMass.GetPoisson(a, x);
        if (!double.IsFinite(kernel))
            return (kernel, kernel);

        if (a > maxMediumShape && x < minContinuedFraction)
            return GetLowerFraction(a, x, kernel);

        if ((a < 1 ? kernel : RegisterMath.Multiply(kernel, a)) == 0)
            return x <= a ? (0, 1) : (1, 0);

        if (a > 1 && x <= a)
            return GetLowerSeries(a, x, kernel);

        return a > maxMediumShape ? GetUpperSeries(a, x, kernel) : GetUpperFraction(a, x, kernel);
    }

    private static (double Lower, double Upper) FromLower(double lower) => (lower, RegisterMath.GetComplement(lower));

    private static (double Lower, double Upper) FromUpper(double upper) => (RegisterMath.GetComplement(upper), upper);

    /// <summary>
    /// The Taylor series for a shape below 1.
    /// </summary>
    /// <param name="a">The shape.</param>
    /// <param name="x">The value.</param>
    /// <param name="logPower">The logarithm of <c>x^a</c>.</param>
    private static (double Lower, double Upper) GetTailsOfSmallShape(double a, double x, double logPower)
    {
        var term = RegisterMath.Multiply(a, x);
        var sum = XLMath.ToZeroIfSubnormal(RegisterMath.Divide(term, RegisterMath.Add(a, 1)));
        for (var i = 2; sum != 0; ++i)
        {
            term = -RegisterMath.Multiply(term, RegisterMath.Divide(x, i));
            var next = RegisterMath.Add(sum, XLMath.ToZeroIfSubnormal(RegisterMath.Divide(term, RegisterMath.Add(a, i))));
            if (next == sum)
                break;

            sum = next;
        }

        // The gamma function is infinite for the smallest shapes.
        var gamma = RegisterMath.Exp(SpecialFunctions.LogGamma(a));
        if (double.IsInfinity(gamma))
            return (gamma, gamma);

        var numerator = RegisterMath.Subtract(
            RegisterMath.Multiply(RegisterMath.Exp(logPower), sum),
            RegisterMath.ExpMinusOne(logPower));
        var quotient = RegisterMath.Divide(numerator, RegisterMath.Multiply(a, gamma));
        var upper = RegisterMath.Subtract(quotient, GetReciprocalGammaMinusOne(a));
        return upper < 0 ? (1, 0) : FromUpper(upper);
    }

    /// <summary>
    /// The value of <c>1/gamma(a+1)-1</c> for a shape between 0 and 1.
    /// </summary>
    private static double GetReciprocalGammaMinusOne(double a)
    {
        ReadOnlySpan<double> numerator =
        [
            0.577215664901533, -0.409078193005776, -0.230975380857675, 0.0597275330452234, 0.00766968181649490,
            -0.00514889771323592, 0.000589597428611429
        ];
        ReadOnlySpan<double> denominator =
        [
            1, 0.427569613095214, 0.158451672430138, 0.0261132021441447, 0.00423244297896961
        ];
        if (a <= 0.5)
        {
            return RegisterMath.Divide(
                RegisterMath.Multiply(a, RegisterMath.GetPolynomial(numerator, a)),
                RegisterMath.GetPolynomial(denominator, a));
        }

        ReadOnlySpan<double> numeratorNearOne =
        [
            -0.422784335098468, -0.771330383816272, -0.244757765222226, 0.118378989872749, 0.000930357293360349,
            -0.0118290993445146, 0.00223047661158249, 0.000266505979058923, -0.000132674909766242
        ];
        ReadOnlySpan<double> denominatorNearOne = [1, 0.273076135303957, 0.0559398236957378];
        var t = RegisterMath.Subtract(RegisterMath.Subtract(a, 0.5), 0.5);
        return RegisterMath.Divide(
            RegisterMath.Multiply(RegisterMath.Divide(t, a), RegisterMath.GetPolynomial(numeratorNearOne, t)),
            RegisterMath.GetPolynomial(denominatorNearOne, t));
    }

    /// <summary>
    /// The upper tail for a whole number. It is a finite sum.
    /// </summary>
    private static double GetUpperTailOfWholeShape(int a, double x)
    {
        // The reciprocals of the factorials.
        ReadOnlySpan<double> factors =
        [
            1, 1, 0.5, 0.16666666666666666, 0.041666666666666664, 0.008333333333333333, 0.001388888888888889,
            0.0001984126984126984, 2.48015873015873E-05, 2.7557319223985893E-06, 2.755731922398589E-07, 2.505210838544172E-08,
            2.08767569878681E-09, 1.6059043836821613E-10, 1.1470745597729725E-11, 7.647163731819816E-13, 4.779477332387385E-14,
            2.8114572543455206E-15, 1.5619206968586225E-16, 8.22063524662433E-18
        ];
        return RegisterMath.Multiply(RegisterMath.Exp(-x), RegisterMath.GetPolynomial(factors[..a], x));
    }

    /// <summary>
    /// The upper tail for the shape <c>n+0.5</c>. It is a finite sum and the tail for the shape 0.5.
    /// </summary>
    private static double GetUpperTailOfHalfShape(int n, double x)
    {
        // The factors 2/1, 2^2/(1*3), 2^3/(1*3*5) and so on.
        ReadOnlySpan<double> factors =
        [
            2, 1.3333333333333333, 0.5333333333333333, 0.1523809523809524, 0.033862433862433865, 0.0061568061568061565,
            0.0009472009472009472, 0.00012629345962679296, 1.4858054073740349E-05, 1.5640056919726682E-06,
            1.4895292304501602E-07, 1.2952428090870958E-08, 1.0361942472696766E-09, 7.675512942738345E-11,
            5.293457201888515E-12, 3.4151336786377513E-13, 2.0697779870531825E-14, 1.1827302783161044E-15,
            6.39313663954651E-17, 3.278531610023851E-18
        ];

        const double inverseSqrtPi = 0.5641895835477563;
        var exponent = RegisterMath.Subtract(-x, RegisterMath.Multiply(0.5, ElementaryMath.Log(x)));
        var scale = RegisterMath.Multiply(RegisterMath.Exp(exponent), inverseSqrtPi);
        var sum = RegisterMath.Multiply(x, RegisterMath.GetPolynomial(factors[..n], x));
        return RegisterMath.Add(ErrorFunction.UpperTail(RegisterMath.Sqrt(x)), RegisterMath.Multiply(scale, sum));
    }

    /// <summary>
    /// The Taylor series of the lower tail. It has only positive terms.
    /// </summary>
    private static (double Lower, double Upper) GetLowerSeries(double a, double x, double kernel)
    {
        var term = 1d;
        var sum = 1d;
        do
        {
            a += 1;
            term = RegisterMath.Multiply(term, RegisterMath.Divide(x, a));
            sum = RegisterMath.Add(sum, term);
        }
        while (RegisterMath.Divide(term, sum) > Epsilon);

        return FromLower(RegisterMath.Multiply(kernel, sum));
    }

    /// <summary>
    /// The asymptotic series of the upper tail for a large value.
    /// </summary>
    private static (double Lower, double Upper) GetUpperSeries(double a, double x, double kernel)
    {
        var factor = a;
        var term = 1d;
        var sum = 1d;
        while (true)
        {
            factor = RegisterMath.Subtract(factor, 1);
            var next = RegisterMath.Multiply(term, RegisterMath.Divide(factor, x));
            if (Math.Abs(next) > Math.Abs(term))
                break;

            term = next;
            sum = RegisterMath.Add(sum, term);
            if (RegisterMath.Divide(Math.Abs(term), sum) <= Epsilon)
                break;
        }

        return FromUpper(RegisterMath.Multiply(kernel, RegisterMath.Multiply(RegisterMath.Divide(a, x), sum)));
    }

    /// <summary>
    /// The continued fraction of Legendre for the upper tail.
    /// </summary>
    private static (double Lower, double Upper) GetUpperFraction(double a, double x, double kernel)
    {
        var fraction = ContinuedFraction.Start();
        for (var i = 0; i < MaxSteps && !fraction.IsDone; ++i)
        {
            var half = i / 2;
            fraction.AddStep(i == 0 ? a : i % 2 == 0 ? half : RegisterMath.Subtract(half + 1, a), i % 2 == 0 ? x : 1);
        }

        return FromUpper(RegisterMath.Multiply(kernel, fraction.Value));
    }

    /// <summary>
    /// The continued fraction for the lower tail.
    /// </summary>
    private static (double Lower, double Upper) GetLowerFraction(double a, double x, double kernel)
    {
        var sum = RegisterMath.Add(a, x);
        var fraction = ContinuedFraction.Start();
        fraction.AddStep(a, a);
        for (var i = 1; i < MaxSteps && (i == 1 || !fraction.IsDone); ++i)
            fraction.AddStep(-RegisterMath.Multiply(RegisterMath.Add(a, i - 1), x), RegisterMath.Add(sum, i));

        return FromLower(RegisterMath.Multiply(kernel, fraction.Value));
    }

    /// <summary>
    /// The uniform asymptotic expansion of Temme for a large shape and a value near the mean.
    /// </summary>
    /// <remarks>
    /// Temme (1994). A Set of Algorithms for the Incomplete Gamma Functions.
    /// </remarks>
    private static (double Lower, double Upper) GetTailsNearMean(double a, double x)
    {
        // The value z is u-ln(1+u). The terms cancel out near the mean, so use the series.
        var u = RegisterMath.Divide(RegisterMath.Subtract(x, a), a);
        var ratio = RegisterMath.Divide(u, RegisterMath.Add(u, 2));
        var square = RegisterMath.Multiply(ratio, ratio);
        var term = RegisterMath.Divide(square, 3);
        var sum = term;
        for (var i = 5; ; i += 2)
        {
            term = RegisterMath.Multiply(term, RegisterMath.Divide(RegisterMath.Multiply(square, i - 2), i));
            var next = RegisterMath.Add(sum, term);
            if (next == sum)
                break;

            sum = next;
        }

        var z = RegisterMath.Multiply(ratio, RegisterMath.Subtract(u, 2 * sum));
        var deviance = RegisterMath.Multiply(a, z);
        var eta = RegisterMath.Sqrt(2 * z);
        var correction = GetTemmeSum(a, x < a ? -eta : eta);
        var density = RegisterMath.Multiply(RegisterMath.Exp(-deviance), NormalDistribution.DensityAtZero);
        correction = XLMath.ToZeroIfSubnormal(
            RegisterMath.Multiply(RegisterMath.Divide(density, RegisterMath.Sqrt(a)), correction));
        var tail = XLMath.ToZeroIfSubnormal(ErrorFunction.Erfc(RegisterMath.Sqrt(deviance)) / 2);
        return x > a
            ? FromUpper(RegisterMath.Add(tail, correction))
            : FromLower(RegisterMath.Subtract(tail, correction));
    }

    private static double GetTemmeSum(double a, double eta)
    {
        // The factors of the power series of eta/u. The first factor, 1, is not in the sum.
        ReadOnlySpan<double> factors =
        [
            -0.3333333333333333, 0.08333333333333333, -0.014814814814814815, 0.0011574074074074073, 0.0003527336860670194,
            -0.0001787551440329218, 3.919263178522438E-05, -2.185448510679992E-06, -1.85406221071516E-06, 8.296711340953087E-07,
            -1.7665952736826078E-07, 6.707853543401498E-09, 1.0261809784240309E-08, -4.382036018453353E-09, 9.14769958223679E-10,
            -2.5514193994946248E-11, -5.830772132550426E-11, 2.4361948020667415E-11, -5.0276692801141755E-12,
            1.1004392031956135E-13, 3.371763262400985E-13, -1.392388722418162E-13, 2.8534893807047445E-14, -5.139111834242572E-16,
            -1.9752288294349442E-15, 8.099521156704561E-16
        ];
        Span<double> sums = stackalloc double[factors.Length];
        factors[^2..].CopyTo(sums[^2..]);
        for (var i = factors.Length - 3; i >= 0; --i)
            sums[i] = RegisterMath.Add(factors[i], RegisterMath.Divide(RegisterMath.Multiply(i + 2, sums[i + 2]), a));

        // The expansion does not use the last term.
        return RegisterMath.Divide(
            RegisterMath.GetPolynomial(sums[..^1], eta),
            RegisterMath.Add(1, RegisterMath.Divide(sums[1], a)));
    }

    /// <summary>
    /// Get the value for which a tail has a probability.
    /// </summary>
    /// <param name="a">The shape, a number greater than 0.</param>
    /// <param name="probability">The probability of the tail. The value for 0 and for 1 is an error.</param>
    /// <param name="isUpper">Is it the probability of the upper tail?</param>
    /// <param name="scale">The scale of the distribution. The result does not include it.</param>
    internal static double GetQuantile(double a, double probability, bool isUpper, double scale)
    {
        // Excel has an error for a shape that is so large that the start or its density is infinite.
        var largestStart = GetCube(a, CenterFactors[0]);
        if (IsStartTooLarge(largestStart))
            return double.NaN;

        var startDensity = ProbabilityMass.GetPoisson(a, largestStart);
        if (!double.IsFinite(startDensity))
            return double.IsInfinity(RegisterMath.Multiply(scale, largestStart)) ? double.NaN : startDensity;

        if (probability is 0 or 1)
            return double.NaN;

        if (double.IsSubnormal(a))
            return double.PositiveInfinity;

        if (a == 0.5)
            return GetQuantileOfHalfShape(isUpper ? RegisterMath.GetComplement(probability) : probability);

        if (a == 1)
        {
            const double minComplement = 0.625;
            if (!isUpper)
                return XLMath.ToZeroIfSubnormal(-RegisterMath.LogOnePlus(-probability)) + 0.0;

            return -(probability > minComplement ? RegisterMath.LogOnePlus(probability - 1) : ElementaryMath.Log(probability));
        }

        var start = GetStart(a, probability, isUpper);
        if (start == 0 || !double.IsFinite(start))
            return start;

        return IsStartTooLarge(start) ? double.NaN : XLMath.ToZeroIfSubnormal(FindQuantile(a, probability, isUpper, start));

        static bool IsStartTooLarge(double start) => double.IsInfinity(RegisterMath.Multiply(1.1, 2 * start));
    }

    /// <summary>
    /// The first factors of the approximation of Goldstein (1973). Chi-Square Quantiles, Algorithm 451.
    /// </summary>
    private static ReadOnlySpan<double> CenterFactors =>
    [
        1.0000886, 0.4713941, 0.0001348028, -0.008553069, 0.003125580, -0.0008426812, 0.00009780499
    ];

    private static double GetCube(double a, double root)
    {
        return RegisterMath.Multiply(a, RegisterMath.Multiply(RegisterMath.Multiply(root, root), root));
    }

    /// <summary>
    /// The square of the inverse error function.
    /// </summary>
    private static double GetQuantileOfHalfShape(double lowerProbability)
    {
        if (lowerProbability >= 1)
            return double.NaN;

        var root = NormalDistribution.InverseErrorFunction(lowerProbability);
        return XLMath.ToZeroIfSubnormal(RegisterMath.Multiply(root, root));
    }

    /// <summary>
    /// Get the first value for the search.
    /// </summary>
    private static double GetStart(double a, double probability, bool isUpper)
    {
        // The lower tail is almost x^a/(a*gamma(a)) for a small probability.
        var lowerProbability = isUpper ? RegisterMath.GetComplement(probability) : probability;
        if (2 * a < RegisterMath.Multiply(-1.24, ElementaryMath.Log(lowerProbability)))
        {
            var sum = RegisterMath.Add(RegisterMath.Add(ElementaryMath.Log(lowerProbability), SpecialFunctions.LogGamma(a)), ElementaryMath.Log(a));
            var logarithm = RegisterMath.Divide(sum, a);
            if (!double.IsFinite(logarithm))
                return double.NaN;

            var power = RegisterMath.Exp(logarithm);
            return double.IsSubnormal(power) ? double.PositiveInfinity : power;
        }

        var z = NormalDistribution.Inverse(probability);
        if (isUpper)
            z = -z;

        if (a < 1)
        {
            // The approximation of Wilson and Hilferty.
            var variance = RegisterMath.Divide(1, RegisterMath.Multiply(9, a));
            var root = RegisterMath.Add(RegisterMath.Subtract(1, variance), RegisterMath.Multiply(z, RegisterMath.Sqrt(variance)));
            return root > 0
                ? RegisterMath.Multiply(a, RegisterMath.Exp(RegisterMath.Multiply(3, ElementaryMath.Log(root))))
                : double.NaN;
        }

        ReadOnlySpan<double> factors1 =
        [
            -0.2237368, 0.02607083, 0.01128186, -0.01153761, 0.005169654, 0.002530010, -0.001450117
        ];
        ReadOnlySpan<double> factors2 =
        [
            -0.01513904, -0.008986007, 0.02277679, -0.01323293, -0.006950356, 0.001060438, 0.001565326
        ];
        var reciprocal = RegisterMath.Divide(1, 2 * a);
        Span<double> factors = stackalloc double[factors1.Length];
        for (var i = 0; i < factors.Length; ++i)
            factors[i] = RegisterMath.GetPolynomial([CenterFactors[i], factors1[i], factors2[i]], reciprocal);

        var cubeRoot = RegisterMath.GetPolynomial(factors, RegisterMath.Multiply(z, RegisterMath.Sqrt(reciprocal)));
        return cubeRoot > 0 ? GetCube(a, cubeRoot) : double.NaN;
    }

    /// <summary>
    /// The search of Excel with the method of Halley.
    /// </summary>
    private static double FindQuantile(double a, double probability, bool isUpper, double x)
    {
        // Excel uses the other tail for a probability near 1, because it has more digits.
        const double maxProbability = 0.9999;
        const double tolerance = 1E-12;
        const int maxSteps = 105;
        var isOther = probability > maxProbability;
        var target = isOther ? RegisterMath.GetComplement(probability) : probability;
        var best = x;
        var bestError = double.PositiveInfinity;
        for (var step = 0; ; ++step)
        {
            var (lower, upper) = GetTails(a, x);
            if (!double.IsFinite(lower))
                return lower;

            var tail = XLMath.ToZeroIfSubnormal(isUpper == isOther ? lower : upper);
            var difference = isUpper == isOther ? RegisterMath.Subtract(tail, target) : RegisterMath.Subtract(target, tail);
            var error = Math.Abs(difference);
            if (error < bestError)
                (best, bestError) = (x, error);

            if (error == 0 || (step >= maxSteps && bestError <= RegisterMath.Multiply(tolerance, target)))
                return best;

            var density = GetDensity(a, x);
            if (density == 0)
                return x;

            if (!double.IsFinite(density))
                return density;

            var slope = RegisterMath.Subtract(RegisterMath.Divide(RegisterMath.Subtract(a, 1), x), 1);
            var curvature = XLMath.ToZeroIfSubnormal(RegisterMath.Multiply(difference, slope));
            var divisor = RegisterMath.Subtract(2 * density, curvature);
            var correction = divisor == 0 || !double.IsFinite(divisor)
                ? RegisterMath.Divide(difference, density)
                : RegisterMath.Divide(XLMath.ToZeroIfSubnormal(2 * difference), divisor);
            if (!double.IsFinite(correction) || double.IsSubnormal(correction))
                return best;

            var next = RegisterMath.Subtract(x, correction);
            if (next == 0)
                return double.PositiveInfinity;

            if (next < 0 || double.IsInfinity(next))
                return double.NaN;

            if (Math.Abs(RegisterMath.Subtract(next, x)) <= Epsilon * x)
                return best;

            if (step >= maxSteps)
                return double.NaN;

            x = next;
        }
    }

    /// <summary>
    /// The density of the gamma distribution with a scale of 1.
    /// </summary>
    private static double GetDensity(double a, double x)
    {
        var factor = RegisterMath.Divide(a, x);
        if (double.IsInfinity(factor))
            return double.NaN;

        var mass = ProbabilityMass.GetPoisson(a, x);
        if (!double.IsFinite(mass))
            return mass;

        var density = RegisterMath.Multiply(mass, factor);
        return double.IsFinite(density) ? XLMath.ToZeroIfSubnormal(density) : double.NaN;
    }
}
