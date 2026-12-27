using System;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// The gamma function with the steps of Excel.
/// </summary>
/// <remarks>
/// The steps come from the repository <c>DnaCalc/DnaCalc</c>. See <c>THIRD-PARTY-NOTICES.md</c>.
/// </remarks>
internal static class GammaFunction
{
    /// <summary>
    /// Get the value of the gamma function.
    /// </summary>
    /// <returns>
    /// A result that is not finite is an error of Excel: infinity is <see cref="XLError.DivisionByZero"/>, and
    /// <see cref="double.NaN"/> is <see cref="XLError.NumberInvalid"/>.
    /// </returns>
    internal static double GetValue(double x)
    {
        // Excel uses zero for a divisor without all digits.
        if (double.IsSubnormal(x))
            return x < 0 && XLMath.IsZeroAsLogical(-x) ? double.NaN : double.PositiveInfinity;

        var size = Math.Abs(x);
        var whole = Math.Floor(size);
        var fraction = size - whole;
        if (fraction == 0)
            return x <= 0 ? double.NaN : GetFactorial(x);

        var result = fraction == 0.5 ? GetValueOfHalf(x, whole) : GetGeneralValue(x);
        return double.IsFinite(result) ? result : double.NaN;
    }

    /// <summary>
    /// The value for a whole number is the factorial of the number before it.
    /// </summary>
    private static double GetFactorial(double x)
    {
        const double maxNumber = 171;
        const double minSeries = 89;
        if (x > maxNumber)
            return double.NaN;

        if (x >= minSeries)
            return GetSeries(x);

        // Excel multiplies the numbers from the largest one to the smallest one.
        var product = 1d;
        for (var i = x - 1; i > 1; --i)
            product *= i;

        return product;
    }

    /// <summary>
    /// The value for a whole number and a half is the product of the numbers below it and the square root of pi.
    /// </summary>
    private static double GetValueOfHalf(double x, double whole)
    {
        const double maxWhole = 171;
        if (whole > maxWhole)
            return x < 0 ? 0 : double.NaN;

        var product = 1d;
        for (var i = 0; i < whole; ++i)
            product *= i + 0.5;

        const double sqrtPi = 1.772453850905516;
        var value = RegisterMath.Multiply(product, sqrtPi);
        return x < 0 ? GetReflection(-x, value, -x) : value;
    }

    private static double GetGeneralValue(double x)
    {
        const double minSeries = 10;
        if (x >= minSeries)
            return GetSeries(x);

        if (x <= -minSeries)
            return GetValueOfNegative(-x);

        const double epsilon = 1d / (1L << 52);
        if (Math.Abs(x) <= epsilon)
        {
            const double eulerGamma = 0.5772156649015329;
            return RegisterMath.Subtract(RegisterMath.Divide(1, x), eulerGamma);
        }

        var product = 1d;
        if (x > 1)
        {
            var whole = Math.Floor(x);
            for (var i = 1; i < whole; ++i)
                product = RegisterMath.Multiply(product, x - i);

            return RegisterMath.Multiply(product, GetValueOfCenter(RegisterMath.Add(1, x - whole)));
        }

        // Divide by the numbers from this one to the one between 1 and 2.
        for (; x < 1; x = RegisterMath.Add(x, 1))
            product = RegisterMath.Divide(product, x);

        return RegisterMath.Multiply(product, GetValueOfCenter(x));
    }

    /// <summary>
    /// The value for a number from 1 to 2.
    /// </summary>
    private static double GetValueOfCenter(double x)
    {
        ReadOnlySpan<double> numerator =
        [
            3.4180692117268263, 1.3174964946344365, 0.6997648962939312, 0.15174525043753528, 0.04296380643214997,
            0.00673697730333735, 0.0008566183084485518, 0.00015766050627472386
        ];
        ReadOnlySpan<double> denominator =
        [
            -3.814697265625E-06, 3.41811160814122, 3.2902398269713293, -0.7808871978294449, -0.45358961406396264,
            0.18804271305011713, -0.02534018003656855, 0.0012175741075146932
        ];
        return RegisterMath.Divide(RegisterMath.GetPolynomial(numerator, x), RegisterMath.GetPolynomial(denominator, x));
    }

    /// <summary>
    /// Stirling's formula for a number that is not less than 10.
    /// </summary>
    private static double GetSeries(double x)
    {
        ReadOnlySpan<double> series =
        [
            1, 0.08333333333333333, 0.003472222222222222, -0.0026813271604938273, -0.00022947209362139917,
            0.0007840392217200666, 6.972813758365857E-5, -0.0005921664373536939, -5.171790908260592E-5,
            0.0008394987206720873, 7.204895416020011E-5, -0.0019144384985654776, -0.00016251626278391583,
            0.00640336283380807, 0.0005401647678926045, -0.02952788094569912
        ];

        // The power x^x is too large for some numbers, so Excel multiplies with x^(x/2) two times.
        var half = x / 2;
        var whole = Math.Floor(half);
        var fractionPower = RegisterMath.Exp(RegisterMath.Multiply(half - whole, ElementaryMath.Log(x)));
        var power = RegisterMath.Multiply(GetPower(x, (int)whole), fractionPower);
        var reciprocal = RegisterMath.Divide(1, x);
        var factor = RegisterMath.Multiply(RegisterMath.Exp(-x), RegisterMath.Sqrt(reciprocal));
        var product = RegisterMath.Multiply(RegisterMath.Multiply(power, factor), power);

        const double sqrtTwoPi = 2.5066282746310002;
        return RegisterMath.Multiply(
            RegisterMath.Multiply(product, sqrtTwoPi),
            RegisterMath.GetPolynomial(series, reciprocal));
    }

    /// <summary>
    /// The power for a whole exponent that is greater than 0.
    /// </summary>
    private static double GetPower(double x, int exponent)
    {
        var product = 1d;
        for (; ; x = RegisterMath.Multiply(x, x))
        {
            if (exponent % 2 != 0)
                product = RegisterMath.Multiply(product, x);

            exponent /= 2;
            if (exponent == 0)
                return product;
        }
    }

    /// <summary>
    /// Get the value for the negative of a number that is not less than 10.
    /// </summary>
    private static double GetValueOfNegative(double x)
    {
        const double minZero = 172;
        if (x >= minZero)
            return 0;

        // The sine uses the distance to the nearest whole number.
        var fraction = x - Math.Floor(x);
        var distance = Math.Min(fraction, 1 - fraction);
        var sine = CircularMath.Sin(RegisterMath.Multiply(Math.PI, distance));
        return GetReflection(x, GetSeries(x), RegisterMath.Multiply(sine, x));
    }

    /// <summary>
    /// Get the value for the negative of a number with the reflection formula.
    /// </summary>
    /// <param name="x">The number.</param>
    /// <param name="value">The value for the number.</param>
    /// <param name="divisor">The product of the number and the sine.</param>
    private static double GetReflection(double x, double value, double divisor)
    {
        var size = XLMath.ToZeroIfSubnormal(RegisterMath.Divide(RegisterMath.Divide(Math.PI, value), divisor));
        return size != 0 && Math.Floor(x) % 2 == 0 ? -size : size;
    }
}
