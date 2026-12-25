using System;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// The Bessel functions of a whole order. A result that is too large for a <see cref="double"/> is infinite.
/// </summary>
/// <remarks>
/// The numbers of the formulas are from Abramowitz and Stegun, Handbook of Mathematical Functions.
/// </remarks>
internal static class BesselFunctions
{
    /// <summary>
    /// The largest order. The number of steps of the calculation grows with the order.
    /// </summary>
    internal const int MaxOrder = 10_000_000;


    private const double EulerGamma = 0.57721566490153286061;

    /// <summary>
    /// The asymptotic expansions have the precision of a <see cref="double"/> from this argument.
    /// </summary>
    private const double AsymptoticLimit = 25;

    /// <summary>
    /// A result has no digits if its natural logarithm is less than this number.
    /// </summary>
    private const double UnderflowLogarithm = -760;

    /// <summary>
    /// A result is too large if its natural logarithm is more than this number.
    /// </summary>
    private const double OverflowLogarithm = 711;

    /// <summary>
    /// Is the argument of <see cref="J"/> or <see cref="Y"/> too large for Excel? The function for a large argument is the cosine or
    /// the sine of a phase, and the phase has a limit. A larger order starts with the results of the orders 0 and 1.
    /// </summary>
    internal static bool IsTooLarge(double x, double order)
    {
        const double maxPhase = (1 << 27) - 1;
        var phase = Math.Abs(x) - (order == 1 ? 3 * Math.PI / 4 : Math.PI / 4);
        return phase >= maxPhase;
    }

    /// <summary>
    /// The Bessel function of the first kind.
    /// </summary>
    internal static double J(CalcContext ctx, double x, int order)
    {
        return ReflectOddOrder(JOfPositive(ctx, Math.Abs(x), order), x, order);
    }

    /// <summary>
    /// The modified Bessel function of the first kind.
    /// </summary>
    internal static double I(CalcContext ctx, double x, int order)
    {
        return ReflectOddOrder(IOfPositive(ctx, Math.Abs(x), order), x, order);
    }

    /// <summary>
    /// The Bessel function of the second kind for a positive number.
    /// </summary>
    internal static double Y(CalcContext ctx, double x, int order)
    {
        // 9.2.6 has enough precision only for an order that is small in comparison with x.
        if (IsAsymptotic(x, order))
            return AsymptoticJY(x, order).Y;

        var (previous, current) = x < AsymptoticLimit
            ? SmallY(ctx, x)
            : (AsymptoticJY(x, 0).Y, AsymptoticJY(x, 1).Y);
        if (order == 0)
            return previous;

        for (var k = 1; k < order && double.IsFinite(current); ++k)
        {
            ctx.ThrowIfCancelled();
            (previous, current) = (current, 2 * k / x * current - previous);
        }

        return current;
    }

    /// <summary>
    /// The modified Bessel function of the second kind for a positive number.
    /// </summary>
    internal static double K(CalcContext ctx, double x, int order)
    {
        var length = double.Hypot(order, x);
        var logarithm = -GetModifiedExponent(x, order, length) - Math.Log(2 * length / Math.PI) / 2;
        if (logarithm < UnderflowLogarithm)
            return 0;
        if (logarithm > OverflowLogarithm)
            return double.PositiveInfinity;

        // The values of the recurrence do not have the factor exp(-x).
        var (previous, current) = ScaledK(x);
        if (order == 0)
            return previous * Math.Exp(-x);

        var exponent = 0;
        for (var k = 1; k < order; ++k)
        {
            ctx.ThrowIfCancelled();
            (previous, current) = (current, 2 * k / x * current + previous);
            if (current > LargeNumber)
            {
                previous *= SmallNumber;
                current *= SmallNumber;
                exponent += ScaleExponent;
            }
        }

        // exp(-x) can be too small, although the result is not. The first part of the logarithm of 2 has zeros at the end,
        // so its product is exact.
        const double ln2High = 6.93147180369123816490e-01;
        const double ln2Low = 1.90821492927058770002e-10;
        var power = (int)Math.Round(x / (ln2High + ln2Low));
        return Math.ScaleB(current * Math.Exp(-(x - power * ln2High - power * ln2Low)), exponent - power);
    }

    #region Scaled numbers

    // A value of a recurrence or a series can be out of the range of a double, although the result is not. The values then get
    // a factor that is a power of 2.
    private const int ScaleExponent = 500;
    private static readonly double LargeNumber = Math.ScaleB(1, ScaleExponent);
    private static readonly double SmallNumber = Math.ScaleB(1, -ScaleExponent);

    #endregion

    private static double ReflectOddOrder(double value, double x, int order)
    {
        return x < 0 && order % 2 != 0 ? -value : value;
    }

    private static double JOfPositive(CalcContext ctx, double x, int order)
    {
        if (x == 0)
            return order == 0 ? 1 : 0;

        if (order > x && GetOscillatingExponent(x, order) < UnderflowLogarithm)
            return 0;

        // The terms of the series only get smaller, so the sum does not lose digits.
        if (x * x / 4 <= order + 1d)
            return PowerSeries(ctx, x, order, -1);

        if (x < AsymptoticLimit)
            return SmallJ(ctx, x, order);

        if (IsAsymptotic(x, order))
            return AsymptoticJY(x, order).J;

        var (zeroOrder, firstOrder) = (AsymptoticJY(x, 0).J, AsymptoticJY(x, 1).J);
        if (order > x)
            return DownwardJ(ctx, x, order, zeroOrder, firstOrder);

        // 9.1.27. The upward recurrence is stable while the order is less than x.
        var (previous, current) = (zeroOrder, firstOrder);
        for (var k = 1; k < order; ++k)
        {
            ctx.ThrowIfCancelled();
            (previous, current) = (current, 2 * k / x * current - previous);
        }

        return order == 0 ? previous : current;
    }

    private static double IOfPositive(CalcContext ctx, double x, int order)
    {
        if (x == 0)
            return order == 0 ? 1 : 0;

        var length = double.Hypot(order, x);
        // The product 2 * PI * length can be infinite.
        var logarithm = GetModifiedExponent(x, order, length) - (Math.Log(2 * Math.PI) + Math.Log(length)) / 2;
        if (logarithm > OverflowLogarithm)
            return double.PositiveInfinity;

        // The approximation of the logarithm is good only for a large order or a large x. A result near 1 has neither.
        return logarithm < UnderflowLogarithm ? 0 : PowerSeries(ctx, x, order, 1);
    }

    /// <summary>
    /// The logarithm of the main factor of the modified function I, from 9.7.7. The function K has the reciprocal of the factor.
    /// </summary>
    private static double GetModifiedExponent(double x, int order, double length)
    {
        return order == 0 ? x : length + order * Math.Log(x / (order + length));
    }

    /// <summary>
    /// The logarithm of the main factor of the function J for an order that is more than x, from 9.3.7.
    /// </summary>
    private static double GetOscillatingExponent(double x, int order)
    {
        var length = Math.Sqrt((order - x) * (order + x));

        // The quotient (order + length) / x can be infinite.
        return length - order * (Math.Log(order + length) - Math.Log(x));
    }

    private static bool IsAsymptotic(double x, int order)
    {
        return x >= AsymptoticLimit && x >= (double)order * order / 2;
    }

    /// <summary>
    /// The power series 9.1.10 and 9.6.10.
    /// </summary>
    /// <param name="ctx">Calculation context.</param>
    /// <param name="x">The argument, a positive number.</param>
    /// <param name="order">The order.</param>
    /// <param name="sign">-1 for the function J, 1 for the function I.</param>
    private static double PowerSeries(CalcContext ctx, double x, int order, int sign)
    {
        // The first term (x/2)^order/order!
        var factor = 1d;
        var exponent = 0;
        for (var k = 1; k <= order; ++k)
        {
            ctx.ThrowIfCancelled();
            factor *= x / 2 / k;
            if (factor > LargeNumber)
            {
                factor *= SmallNumber;
                exponent += ScaleExponent;
            }
            else if (factor < SmallNumber)
            {
                factor *= LargeNumber;
                exponent -= ScaleExponent;
            }
        }

        var square = x / 2 * (x / 2);
        var sum = 1d;
        var term = 1d;
        for (var k = 1; Math.Abs(term) > sum * 1e-17; ++k)
        {
            ctx.ThrowIfCancelled();
            term *= sign * square / (k * ((double)order + k));
            sum += term;
            if (sum > LargeNumber)
            {
                sum *= SmallNumber;
                term *= SmallNumber;
                exponent += ScaleExponent;
            }
        }

        return Math.ScaleB(factor * sum, exponent);
    }

    /// <summary>
    /// The functions J and Y for a large x, from 9.2.5 to 9.2.10.
    /// </summary>
    private static (double J, double Y) AsymptoticJY(double x, int order)
    {
        var square = 4d * order * order;
        var p = 1d;
        var q = 0d;
        var term = 1d;
        for (var k = 1; Math.Abs(term) > 1e-17; ++k)
        {
            var odd = 2d * k - 1;
            term *= (square - odd * odd) / (k * 8 * x);
            switch (k % 4)
            {
                case 1:
                    q += term;
                    break;
                case 2:
                    p -= term;
                    break;
                case 3:
                    q -= term;
                    break;
                default:
                    p += term;
                    break;
            }
        }

        // The angle x - pi/4 - order*pi/2. A subtraction from x loses the digits of the angle.
        var (sin, cos) = Math.SinCos(x);
        (sin, cos) = ((sin - cos) / Math.Sqrt(2), (sin + cos) / Math.Sqrt(2));
        (sin, cos) = (order % 4) switch
        {
            0 => (sin, cos),
            1 => (-cos, sin),
            2 => (-sin, -cos),
            _ => (cos, -sin),
        };

        // The product of pi and x can be too large.
        var amplitude = Math.Sqrt(2 / Math.PI / x);
        return (amplitude * (p * cos - q * sin), amplitude * (p * sin + q * cos));
    }

    /// <summary>
    /// The function J for a large x and an order that is more than x.
    /// </summary>
    private static double DownwardJ(CalcContext ctx, double x, int order, double zeroOrder, double firstOrder)
    {
        // The recurrence is stable in this direction. A start with any numbers gives a multiple of J after some steps.
        var next = 0d;
        var current = 1d;
        var exponent = 0;
        var (result, resultExponent) = (0d, 0);
        for (var k = order + 20 + (int)(10 * Math.Cbrt(order)); k > 0; --k)
        {
            ctx.ThrowIfCancelled();
            if (k == order)
                (result, resultExponent) = (current, exponent);

            (next, current) = (current, 2 * k / x * current - next);
            if (Math.Abs(current) > LargeNumber)
            {
                next *= SmallNumber;
                current *= SmallNumber;
                exponent += ScaleExponent;
            }
        }

        // One of the two numbers can be near 0.
        var multiple = Math.Abs(zeroOrder) > Math.Abs(firstOrder) ? zeroOrder / current : firstOrder / next;
        return Math.ScaleB(result * multiple, resultExponent - exponent);
    }

    private static double SmallJ(CalcContext ctx, double x, int order)
    {
        var values = GetSmallJ(ctx, x, stackalloc double[SmallJCount]);
        return values[order];
    }

    /// <summary>
    /// The number of orders of <see cref="GetSmallJ"/>. The largest order for the function is 155.
    /// </summary>
    private const int SmallJCount = 200;

    /// <summary>
    /// The functions J of all orders for a number that is less than <see cref="AsymptoticLimit"/>.
    /// </summary>
    private static ReadOnlySpan<double> GetSmallJ(CalcContext ctx, double x, Span<double> values)
    {
        ctx.ThrowIfCancelled();
        values[^1] = 0;
        values[^2] = SmallNumber;
        for (var k = values.Length - 2; k > 0; --k)
        {
            values[k - 1] = 2 * k / x * values[k] - values[k + 1];
            if (Math.Abs(values[k - 1]) > LargeNumber)
            {
                foreach (ref var value in values[(k - 1)..])
                    value *= SmallNumber;
            }
        }

        // 9.1.46: J0 + 2*(J2 + J4 + ...) = 1
        var sum = 0d;
        for (var k = values.Length - 2; k > 0; k -= 2)
            sum += 2 * values[k];

        sum += values[0];
        foreach (ref var value in values)
            value /= sum;

        return values;
    }

    /// <summary>
    /// The functions Y of the orders 0 and 1 for a number that is less than <see cref="AsymptoticLimit"/>.
    /// </summary>
    private static (double Zero, double First) SmallY(CalcContext ctx, double x)
    {
        // The half of the smallest number is 0.
        var logarithm = Math.Log(x) - Math.Log(2) + EulerGamma;
        if (x < 1e-8)
            return (2 / Math.PI * logarithm, -2 / Math.PI / x);

        // 9.1.88 and 9.1.89
        var j = GetSmallJ(ctx, x, stackalloc double[SmallJCount]);
        var zeroSum = 0d;
        var firstSum = 0d;
        for (var k = SmallJCount / 2 - 1; k > 0; --k)
        {
            var sign = k % 2 == 0 ? 1 : -1;
            zeroSum += sign * j[2 * k] / k;
            firstSum += sign * (2 * k + 1) * j[2 * k + 1] / (k * (k + 1));
        }

        return (2 / Math.PI * (logarithm * j[0] - 2 * zeroSum),
                2 / Math.PI * ((logarithm - 1) * j[1] - j[0] / x - firstSum));
    }

    /// <summary>
    /// The functions K of the orders 0 and 1 without the factor <c>exp(-x)</c>.
    /// </summary>
    private static (double Zero, double First) ScaledK(double x)
    {
        // The limits 9.6.8 and 9.6.9, multiplied by exp(x)
        if (x < 1e-9)
            return ((1 + x) * (Math.Log(2) - Math.Log(x) - EulerGamma), (1 + x) / x);

        var zero = 0d;
        var first = 0d;
        if (x < AsymptoticLimit)
        {
            // The integral 9.6.24. The error of the trapezoidal rule is much smaller than the last digit of a double.
            const double step = 0.125;
            for (var i = 0; ; ++i)
            {
                var halfSinh = Math.Sinh(i * step / 2);
                var coshMinusOne = 2 * halfSinh * halfSinh;
                var term = Math.Exp(-x * coshMinusOne) * (i == 0 ? step / 2 : step);
                zero += term;
                first += term * (1 + coshMinusOne);
                if (term * coshMinusOne < first * 1e-18 && i > 0)
                    return (zero, first);
            }
        }

        // 9.7.2
        var factor = Math.Sqrt(Math.PI / 2 / x);
        for (var (k, term) = (1, factor); Math.Abs(term) > factor * 1e-17; ++k)
        {
            zero += term;
            term *= -(2d * k - 1) * (2 * k - 1) / (k * 8 * x);
        }

        for (var (k, term) = (1, factor); Math.Abs(term) > factor * 1e-17; ++k)
        {
            first += term;
            term *= (4 - (2d * k - 1) * (2 * k - 1)) / (k * 8 * x);
        }

        return (zero, first);
    }
}
