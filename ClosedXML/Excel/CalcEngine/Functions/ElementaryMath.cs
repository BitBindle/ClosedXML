using System;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// The logarithms, the inverse circular functions and the hyperbolic functions of Excel for Windows.
/// </summary>
/// <remarks>
/// Excel calculates a logarithm and an arctangent with 64 bits and then rounds the result to a <see cref="double"/>. So these
/// two functions need more bits than <see cref="Math"/> has. The other functions use them with the steps of
/// <see cref="RegisterMath"/>. The steps are visible in the last digits of a result, for example <c>LOG(1000,10)</c> is
/// 2.9999999999999996.
/// </remarks>
internal static class ElementaryMath
{
    #region Logarithms

    /// <summary>
    /// The natural logarithm.
    /// </summary>
    internal static double Log(double x)
    {
        // The value of ln(2) in Excel has 64 bits. This number is the quotient of it and ln(2).
        return GetLogarithm(x, new NumberPair(1, 1.6530908655709063E-20));
    }

    /// <summary>
    /// The logarithm with the base 10.
    /// </summary>
    internal static double Log10(double x)
    {
        // The value of log10(2) in Excel has 64 bits. This number is the quotient of it and ln(2).
        return GetLogarithm(x, new NumberPair(0.4342944819032518, 1.1000375441892078E-17));
    }

    private static double GetLogarithm(double x, NumberPair scale)
    {
        // Zero and the numbers that are not finite or negative have no digits.
        if (!(x > 0) || double.IsInfinity(x))
            return Math.Log(x);

        if (x == 1)
            return 0;

        // The number is mantissa*2^exponent, and the mantissa is near 1.
        const double sqrt2 = 1.4142135623730951;
        var exponent = Math.ILogB(x);
        var mantissa = Math.ScaleB(x, -exponent);
        if (mantissa > sqrt2)
        {
            mantissa /= 2;
            exponent++;
        }

        // The logarithm of the mantissa is 2*atanh((mantissa-1)/(mantissa+1)).
        var ratio = (NumberPair)(mantissa - 1) / NumberPair.Sum(mantissa, 1);
        var square = ratio * ratio;
        var tail = 0d;
        for (var i = 25; i >= 9; i -= 2)
            tail = 1d / i + tail * square.High;

        var sum = square * tail;
        for (var i = 7; i >= 3; i -= 2)
            sum = square * ((NumberPair)1 / i + sum);

        var ln2 = new NumberPair(0.6931471805599453, 2.3190468138462996E-17);
        var logarithm = exponent * ln2 + 2 * (ratio + ratio * sum);
        return RegisterMath.Round(logarithm * scale);
    }

    #endregion

    #region Inverse circular functions

    /// <summary>
    /// The angle for a tangent.
    /// </summary>
    internal static double Atan(double x)
    {
        if (x == 0 || !double.IsFinite(x))
            return Math.Atan(x);

        var size = Math.Abs(x);
        if (size <= 1)
            return Math.CopySign(RegisterMath.Round(GetAngle(size)), x);

        // The value of pi/2 in Excel has 64 bits.
        var halfPi = new NumberPair(Math.PI / 2, 6.1257422745431E-17);
        return Math.CopySign(RegisterMath.Round(halfPi - GetAngle(1 / (NumberPair)size).To64Bits()), x);
    }

    /// <summary>
    /// Get the angle for a tangent from 0 to 1.
    /// </summary>
    private static NumberPair GetAngle(NumberPair tangent)
    {
        // The tangent of the difference to a near angle is so small that it is the difference.
        var near = Math.Atan(tangent.High);
        var sin = CircularMath.GetSine(near);
        var cos = CircularMath.GetCosine(near);
        var difference = (tangent * cos - sin) / (cos + tangent * sin);
        return NumberPair.Sum(near, difference.High);
    }

    /// <summary>
    /// The angle for a sine from -1 to 1.
    /// </summary>
    internal static double Asin(double x)
    {
        // The second factor is 1+x, but Excel calculates it from the first one.
        var factor1 = RegisterMath.Subtract(1, x);
        var factor2 = RegisterMath.Subtract(2, factor1);
        return Atan(RegisterMath.Divide(x, RegisterMath.Sqrt(RegisterMath.Multiply(factor1, factor2))));
    }

    /// <summary>
    /// The angle for a cosine from -1 to 1.
    /// </summary>
    internal static double Acos(double x) => RegisterMath.Subtract(Math.PI / 2, Asin(x));

    /// <summary>
    /// The angle for a cotangent. It is from 0 to pi.
    /// </summary>
    internal static double Acot(double x)
    {
        if (x == 0)
            return Math.PI / 2;

        var angle = Atan(RegisterMath.Divide(1, x));
        return x < 0 ? RegisterMath.Add(angle, Math.PI) : XLMath.ToZeroIfSubnormal(angle);
    }

    /// <summary>
    /// The angle of a point. One of the coordinates must not be 0.
    /// </summary>
    /// <returns>The angle. It is infinite if the quotient of the coordinates is too large.</returns>
    internal static double Atan2(double y, double x)
    {
        if (x == 0)
            return Math.CopySign(Math.PI / 2, y);

        var ratio = RegisterMath.Divide(y, x);
        if (double.IsInfinity(ratio))
            return ratio;

        var angle = Atan(XLMath.ToZeroIfSubnormal(ratio));
        if (x > 0)
            return angle;

        return RegisterMath.Add(angle, y >= 0 ? Math.PI : -Math.PI);
    }

    #endregion

    #region Hyperbolic functions

    internal static double Sinh(double x)
    {
        return Math.Abs(x) >= 1
            ? RegisterMath.Subtract(RegisterMath.Exp(x), RegisterMath.Exp(-x)) / 2
            : (RegisterMath.ExpMinusOne(x) - RegisterMath.ExpMinusOne(-x)) / 2;
    }

    internal static double Cosh(double x) => RegisterMath.Add(RegisterMath.Exp(x), RegisterMath.Exp(-x)) / 2;

    internal static double Tanh(double x)
    {
        if (Math.Abs(x) >= 1)
        {
            // The quotient of two infinite numbers is not a number.
            var quotient = RegisterMath.Divide(Sinh(x), Cosh(x));
            return double.IsNaN(quotient) ? Math.Sign(x) : quotient;
        }

        var positive = RegisterMath.ExpMinusOne(x);
        var negative = RegisterMath.ExpMinusOne(-x);
        var cosh = RegisterMath.Add(RegisterMath.Add(positive, negative), 2) / 2;
        return RegisterMath.Divide(RegisterMath.Subtract(positive, negative) / 2, cosh);
    }

    /// <summary>
    /// The inverse hyperbolic sine.
    /// </summary>
    /// <returns>The result. It is infinite if the square of the number is too large.</returns>
    internal static double Asinh(double x)
    {
        var size = Math.Abs(x);
        var square = RegisterMath.Multiply(size, size);
        var root = RegisterMath.Sqrt(RegisterMath.Add(square, 1));
        return Math.CopySign(Log(RegisterMath.Add(size, root)), x);
    }

    /// <summary>
    /// The inverse hyperbolic cosine for a number from 1.
    /// </summary>
    /// <returns>The result. It is infinite if the square of the number is too large.</returns>
    internal static double Acosh(double x)
    {
        var square = RegisterMath.Multiply(x, x);
        var root = RegisterMath.Sqrt(RegisterMath.Subtract(square, 1));
        return Log(RegisterMath.Add(x, root));
    }

    /// <summary>
    /// The inverse hyperbolic tangent for a number between -1 and 1.
    /// </summary>
    internal static double Atanh(double x)
    {
        // Excel uses two terms of the series for a smaller number.
        const double maxSeries = 1.0288014587100072E-4;
        if (Math.Abs(x) < maxSeries)
            return RegisterMath.Add(x, x * x * x / 3);

        return 0.5 * Log(RegisterMath.Divide(RegisterMath.Add(1, x), RegisterMath.Subtract(1, x)));
    }

    /// <summary>
    /// The inverse hyperbolic cotangent for a number below -1 or above 1.
    /// </summary>
    internal static double Acoth(double x)
    {
        // Excel uses a series for a larger number.
        const double minSeries = 3.69662725;
        var size = Math.Abs(x);
        var result = size < minSeries
            ? 0.5 * Log(RegisterMath.Divide(size + 1, size - 1))
            : GetSeries(size);

        return result == 0 ? 0 : Math.CopySign(result, x);

        // The series 1/x + 1/(3*x^3) + 1/(5*x^5) + ...
        static double GetSeries(double size)
        {
            var sum = XLMath.ToZeroIfSubnormal(RegisterMath.Divide(1, size));
            var square = RegisterMath.Multiply(size, size);
            var power = size;
            for (var i = 3d; ; i += 2)
            {
                power = RegisterMath.Multiply(power, square);
                var next = RegisterMath.Add(sum, RegisterMath.Divide(1, RegisterMath.Multiply(i, power)));
                if (next == sum)
                    return sum;

                sum = next;
            }
        }
    }

    #endregion
}
