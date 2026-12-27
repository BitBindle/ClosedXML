using System;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// The error function and its complement. Excel calculates them with a rational function for each of three intervals.
/// </summary>
internal static class ErrorFunction
{
    /// <summary>
    /// The limit between the rational functions of the error function and of its complement.
    /// </summary>
    private const double CenterLimit = 0.5;

    /// <summary>
    /// The error function, the integral between 0 and <paramref name="x"/>.
    /// </summary>
    internal static double Erf(double x)
    {
        if (Math.Abs(x) > CenterLimit)
            return Math.CopySign(RegisterMath.Subtract(1, UpperTail(Math.Abs(x))), x);

        ReadOnlySpan<double> numerator =
        [
            1.1170334248975802, 0.14068131264228023, 0.04481917077177939, 0.0018052212007856519, 0.00019223877368396887
        ];
        ReadOnlySpan<double> denominator =
        [
            0.9899450977749467, 0.4546572664299418, 0.09227786828023543, 0.010463519793879432, 0.0006725141344930594,
            1.9975156139294637E-05
        ];
        var square = RegisterMath.Multiply(x, x);
        var product = RegisterMath.Multiply(x, RegisterMath.GetPolynomial(numerator, square));
        return RegisterMath.Divide(XLMath.ToZeroIfSubnormal(product), RegisterMath.GetPolynomial(denominator, square));
    }

    /// <summary>
    /// The complementary error function, the integral between <paramref name="x"/> and infinity.
    /// </summary>
    internal static double Erfc(double x)
    {
        var size = Math.Abs(x);
        var tail = size <= CenterLimit ? RegisterMath.Subtract(1, Erf(size)) : UpperTail(size);
        return XLMath.ToZeroIfSubnormal(x < 0 ? RegisterMath.Subtract(2, tail) : tail);
    }

    /// <summary>
    /// The integral of the error function between two limits.
    /// </summary>
    internal static double Erf(double lowerLimit, double upperLimit)
    {
        return RegisterMath.Subtract(Erf(upperLimit), Erf(lowerLimit));
    }

    /// <summary>
    /// The complementary error function for a number that is not less than <see cref="CenterLimit"/>.
    /// </summary>
    internal static double UpperTail(double x)
    {
        ReadOnlySpan<double> middleNumerator =
        [
            0.9999999999999892, 2.016719098695491, 2.0334493038775228, 1.3036192048424995, 0.5780986302521861,
            0.18275463061854574, 0.04110260172693343, 0.006348969040437286, 0.0006138066387309207, 2.853892058798777E-05
        ];
        ReadOnlySpan<double> middleDenominator =
        [
            1, 3.1450982657907907, 4.582312665466074, 4.081359865933331, 2.4670163186997796, 1.0605339943111198,
            0.3295256097389463, 0.07339642799281594, 0.011278547023686922, 0.0010879439261419052, 5.058391992671494E-05
        ];
        ReadOnlySpan<double> farNumerator =
        [
            1.0001666513688918, 2.4815186024709144, 3.007665078662864, 2.302857616690908, 1.224350916430729,
            0.46212370807529407, 0.12576669612334676, 0.022255175677805633, 0.0025465291507224333
        ];
        ReadOnlySpan<double> farDenominator =
        [
            1, 3.6109180444465654, 6.07899452238681, 6.310184387183285, 4.471532191673218, 2.279306526289092,
            0.8388160818923082, 0.22517246755925643, 0.03944627183270594, 0.004513605399641127
        ];

        // The polynomials of a very large number are infinite.
        var exponential = RegisterMath.Exp(-RegisterMath.Multiply(x, x));
        if (exponential == 0)
            return 0;

        const double farLimit = 4;
        var fraction = x > farLimit
            ? RegisterMath.Divide(RegisterMath.GetPolynomial(farNumerator, x), RegisterMath.GetPolynomial(farDenominator, x))
            : RegisterMath.Divide(RegisterMath.GetPolynomial(middleNumerator, x), RegisterMath.GetPolynomial(middleDenominator, x));
        return RegisterMath.Multiply(exponential, fraction);
    }
}
