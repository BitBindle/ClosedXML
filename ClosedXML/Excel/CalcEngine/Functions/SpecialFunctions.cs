using System;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// The gamma function and other functions that the statistical distributions use.
/// </summary>
internal static class SpecialFunctions
{
    /// <summary>
    /// The smallest number that has the full number of digits.
    /// </summary>
    internal const double MinNormal = 2.2250738585072014E-308;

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
}
