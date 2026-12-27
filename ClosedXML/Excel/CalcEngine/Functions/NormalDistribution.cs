using System;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// The standard normal distribution.
/// </summary>
internal static class NormalDistribution
{
    /// <summary>
    /// The value of <c>1/sqrt(2*pi)</c>.
    /// </summary>
    internal const double DensityAtZero = 0.3989422804014327;

    /// <summary>
    /// The value of <c>1/sqrt(2)</c>.
    /// </summary>
    internal const double InverseSqrt2 = 0.7071067811865476;

    /// <summary>
    /// The value of the density function at <paramref name="z"/>. A result that is less than the smallest normal number is 0.
    /// </summary>
    internal static double Density(double z)
    {
        var square = RegisterMath.Multiply(z, z);
        return XLMath.ToZeroIfSubnormal(RegisterMath.Multiply(RegisterMath.Exp(-square / 2), DensityAtZero));
    }

    /// <summary>
    /// The probability that a value is not more than <paramref name="z"/>. A result that is less than the smallest normal
    /// number is 0.
    /// </summary>
    internal static double Cumulative(double z)
    {
        // Excel uses the complementary error function for both tails.
        var tail = ErrorFunction.Erfc(RegisterMath.Multiply(Math.Abs(z), InverseSqrt2)) / 2;
        return XLMath.ToZeroIfSubnormal(z < 0 ? tail : RegisterMath.Subtract(1, tail));
    }

    /// <summary>
    /// Get the value for a probability of the normal distribution.
    /// </summary>
    /// <returns><see cref="double.NaN"/>, if Excel has the error <see cref="XLError.NumberInvalid"/>.</returns>
    internal static double GetQuantile(double probability, double mean, double standardDeviation)
    {
        if (probability >= 1 || !IsPositive(probability) || !IsPositive(standardDeviation))
            return double.NaN;

        var difference = RegisterMath.Multiply(standardDeviation, Inverse(probability));
        var value = RegisterMath.Add(mean, XLMath.ToZeroIfSubnormal(difference));
        return double.IsFinite(value) ? value : double.NaN;

        static bool IsPositive(double number) => number > 0 && !XLMath.IsZeroAsLogical(number);
    }

    /// <summary>
    /// The value for which <see cref="Cumulative"/> gives the <paramref name="probability"/>.
    /// </summary>
    /// <param name="probability">A probability between 0 and 1, both exclusive.</param>
    internal static double Inverse(double probability)
    {
        const double minLowerCenter = -0.425;
        var distance = probability - 0.5;
        if (distance < minLowerCenter)
            return -InverseOfTail(probability);

        if (probability > MaxCenter)
            return InverseOfTail(1 - probability);

        var size = 2 * Math.Abs(distance);
        return Math.CopySign(RegisterMath.Multiply(InverseErrorFunction(size, 1 - size), Math.Sqrt(2)), distance);
    }

    /// <summary>
    /// The limit between the center and the upper tail. Excel uses it for the normal distribution and for the error function.
    /// </summary>
    private const double MaxCenter = 15d / 16;

    /// <summary>
    /// The value for which the error function gives <paramref name="x"/>.
    /// </summary>
    /// <param name="x">A number from 0 to 1.</param>
    internal static double InverseErrorFunction(double x)
    {
        var complement = RegisterMath.GetComplement(x);
        return x > MaxCenter
            ? RegisterMath.Multiply(InverseOfTail(complement / 2), InverseSqrt2)
            : InverseErrorFunction(x, complement);
    }

    /// <summary>
    /// The inverse error function for a number from 0 to <see cref="MaxCenter"/>. Excel calculates it with a rational function
    /// for each of three intervals.
    /// </summary>
    private static double InverseErrorFunction(double x, double complement)
    {
        ReadOnlySpan<double> centerNumerator =
        [
            0.886226925452758, -3.3766357514145087, 5.1435404286931545, -3.9757965734067304, 1.6281100544846556,
            -0.3322941145347177, 0.027356373384411086, -0.0004330290706835211
        ];
        ReadOnlySpan<double> centerDenominator =
        [
            1, -4.0719248245651825, 6.7259595602369355, -5.758642552888369, 2.7010353983086173, -0.6700174948333386,
            0.07626943316586525, -0.002646479498649158
        ];
        ReadOnlySpan<double> middleNumerator =
        [
            0.275023361607254, 7.990196417932504, 5.408036523806584, -39.367053299570436, 30.976557991052122,
            -3.0532108554060295, -2.3976335414463774, 0.25847255069830466
        ];
        ReadOnlySpan<double> middleDenominator =
        [
            1, 14.39632192561636, -6.567659888139633, -43.13381861299162, 47.829918125451506, -13.421522241839597
        ];
        ReadOnlySpan<double> farNumerator =
        [
            0.7544123359505395, -22.671853278015895, 266.5928863464388, -1516.411994362311, 3986.6800664834323,
            -2404.4850291650655, -7373.827195352679, 7896.77800715066, 3792.9191227856427, -2268.4679387671704
        ];
        ReadOnlySpan<double> farDenominator =
        [
            1, -30.785006938269603, 374.84477038951684, -2257.3172698821236, 6685.428862859329, -7097.07852248484,
            -5599.514967112206, 11958.593279730147, 830.4309565647657, -2326.6036307843597
        ];

        const double maxCenterSquare = 0.5;
        const double maxMiddle = 0.85;
        const double farOrigin = 225d / 256;
        var square = RegisterMath.Multiply(x, x);
        if (square <= maxCenterSquare)
            return RegisterMath.Multiply(x, GetQuotient(centerNumerator, centerDenominator, square));

        var factor = x <= maxMiddle
            ? GetQuotient(middleNumerator, middleDenominator, square)
            : GetQuotient(farNumerator, farDenominator, x - farOrigin);
        return RegisterMath.Multiply(RegisterMath.Sqrt(-Math.Log(complement)), factor);
    }

    /// <summary>
    /// The value for which the upper tail has the <paramref name="probability"/>.
    /// </summary>
    /// <param name="probability">A probability that is not more than 0.075.</param>
    /// <remarks>
    /// Wichura, M. J. (1988). Algorithm AS241: The Percentage Points of the Normal Distribution.
    /// </remarks>
    private static double InverseOfTail(double probability)
    {
        ReadOnlySpan<double> middleNumerator =
        [
            1.4234371107496835, 4.630337846156546, 5.769497221460691, 3.6478483247632045, 1.2704582524523684,
            0.2417807251774506, 0.022723844989269184, 0.0007745450142783414
        ];
        ReadOnlySpan<double> middleDenominator =
        [
            1, 2.053191626637759, 1.6763848301838038, 0.6897673349851, 0.14810397642748008, 0.015198666563616457,
            0.0005475938084995345, 1.0507500716444169E-09
        ];
        ReadOnlySpan<double> tailNumerator =
        [
            6.657904643501103, 5.463784911164114, 1.7848265399172913, 0.29656057182850487, 0.026532189526576124,
            0.0012426609473880784, 2.7115555687434876E-05, 2.0103343992922881E-07
        ];
        ReadOnlySpan<double> tailDenominator =
        [
            1, 0.599832206555888, 0.1369298809227358, 0.014875361290850615, 0.0007868691311456133,
            1.8463183175100548E-05, 1.421511758316446E-07, 2.0442631033899397E-15
        ];

        const double maxMiddle = 5;
        var root = RegisterMath.Sqrt(-Math.Log(probability));
        return root <= maxMiddle
            ? GetQuotient(middleNumerator, middleDenominator, root - 1.6)
            : GetQuotient(tailNumerator, tailDenominator, root - maxMiddle);
    }

    private static double GetQuotient(ReadOnlySpan<double> numerator, ReadOnlySpan<double> denominator, double x)
    {
        return RegisterMath.Divide(RegisterMath.GetPolynomial(numerator, x), RegisterMath.GetPolynomial(denominator, x));
    }
}
