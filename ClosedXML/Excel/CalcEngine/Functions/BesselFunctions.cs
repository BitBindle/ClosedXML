using System;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// The Bessel functions of a whole order. Without a result, the functions return a number that is not finite.
/// </summary>
/// <remarks>
/// The functions have the approximations of Excel, so a result has an error of about 1E-8. The polynomials for the functions I
/// and K are 9.8.1 to 9.8.8 from Abramowitz and Stegun, Handbook of Mathematical Functions. See <c>THIRD-PARTY-NOTICES.md</c>
/// for the source of the steps.
/// </remarks>
internal static class BesselFunctions
{
    /// <summary>
    /// The largest order. The number of steps of the calculation grows with the order.
    /// </summary>
    internal const int MaxOrder = 10_000_000;

    /// <summary>
    /// The approximations for a large number have the angle <c>x-phase</c>. The constant is pi/4.
    /// </summary>
    private const double PhaseOfOrder0 = 0.785398164;

    /// <summary>
    /// The phase of the order 1, 3*pi/4.
    /// </summary>
    private const double PhaseOfOrder1 = 2.356194491;

    /// <summary>
    /// The factor 2/pi.
    /// </summary>
    private const double TwoOverPi = 0.636619772;

    /// <summary>
    /// The functions J and Y have a rational approximation below this number.
    /// </summary>
    private const double MinLarge = 8;

    /// <summary>
    /// The functions I have a power series below this number.
    /// </summary>
    private const double MinLargeModified = 3.75;

    /// <summary>
    /// Is the argument of <see cref="J"/> or <see cref="Y"/> too large for Excel? The angle has a limit. A larger order starts
    /// with the results of the orders 0 and 1.
    /// </summary>
    internal static bool IsTooLarge(double x, double order)
    {
        const double maxAngle = (1 << 27) - 1;
        return RegisterMath.Subtract(Math.Abs(x), order == 1 ? PhaseOfOrder1 : PhaseOfOrder0) > maxAngle;
    }

    /// <summary>
    /// The Bessel function of the first kind.
    /// </summary>
    internal static double J(CalcContext ctx, double x, int order)
    {
        var size = Math.Abs(x);
        return ReflectOddOrder(order switch
        {
            0 => J0(size),
            1 => J1(size),
            _ when x == 0 => 0,
            _ when double.IsSubnormal(x) => double.NaN,
            _ when size > order => GetHigherOrder(ctx, size, order, J0(size), J1(size), isModified: false),
            _ => GetJOfLargeOrder(ctx, size, order)
        }, x, order);
    }

    /// <summary>
    /// The modified Bessel function of the first kind.
    /// </summary>
    internal static double I(CalcContext ctx, double x, int order)
    {
        // This is the limit of Excel. The function EXP accepts a larger number.
        const double maxSize = 709.7;
        var size = Math.Abs(x);
        if (size > maxSize)
            return double.NaN;

        return ReflectOddOrder(order switch
        {
            0 => I0(size),
            1 => I1(size),
            _ when x == 0 => 0,
            _ => GetIOfHigherOrder(ctx, size, order)
        }, x, order);
    }

    /// <summary>
    /// The Bessel function of the second kind for a positive number.
    /// </summary>
    internal static double Y(CalcContext ctx, double x, int order)
    {
        Number result = order switch
        {
            0 => Y0(x),
            1 => Y1(x),
            _ when double.IsSubnormal(x) => double.NaN,
            _ => GetHigherOrder(ctx, x, order, Y0(x), Y1(x), isModified: false)
        };
        return result.Value;
    }

    /// <summary>
    /// The modified Bessel function of the second kind for a positive number.
    /// </summary>
    internal static double K(CalcContext ctx, double x, int order)
    {
        if (double.IsSubnormal(x))
            return double.NaN;

        Number result = order switch
        {
            0 => K0(x),
            1 => K1(x),
            _ => GetHigherOrder(ctx, x, order, K0(x), K1(x), isModified: true)
        };
        return result.Value;
    }

    private static double ReflectOddOrder(Number value, double x, int order)
    {
        return x < 0 && order % 2 != 0 ? -value.Value : value.Value;
    }

    #region Order 0 and 1

    private static Number J0(Number x)
    {
        return x.Value < MinLarge
            ? GetRational(x * x,
                [57568490574, -13362590354, 651619640.7, -11214424.18, 77392.33017, -184.9052456],
                [57568490411, 1029532985, 9494680.718, 59272.64853, 267.8532712, 1])
            : GetWave(x, PhaseOfOrder0,
                // Two digits of the second number are exchanged. The correct number is -0.1098628627E-2.
                [1, -0.1098628267E-2, 0.2734510407E-4, -0.2073370639E-5, 0.2093887211E-6],
                [-0.1562499995E-1, 0.1430488765E-3, -0.6911147651E-5, 0.7621095161E-6, -0.934935152E-7],
                isSecondKind: false);
    }

    private static Number J1(Number x)
    {
        return x.Value < MinLarge
            ? GetRational(x * x,
                [72362614232, -7895059235, 242396853.1, -2972611.439, 15704.48260, -30.16036606],
                [144725228442, 2300535178, 18583304.74, 99447.43394, 376.9991397, 1],
                x.Value)
            : GetWave(x, PhaseOfOrder1,
                // The third number is there two times. The correct polynomial has it only one time.
                [1, 0.183105E-2, -0.3516396496E-4, -0.3516396496E-4, 0.2457520174E-5, -0.240337019E-6],
                PhaseCorrectionOfOrder1,
                isSecondKind: false);
    }

    private static Number Y0(double x)
    {
        if (x >= MinLarge)
        {
            return GetWave(x, PhaseOfOrder0,
                [1, -0.1098628627E-2, 0.2734510407E-4, -0.2073370639E-5, 0.2093887211E-6],
                [-0.1562499995E-1, 0.1430488765E-3, -0.6911147651E-5, 0.7621095161E-6, -0.934945152E-7],
                isSecondKind: true);
        }

        Number number = x;
        var rational = GetRational(number * number,
            [-2957821389, 7062834065, -512359803.6, 10879881.29, -86327.92757, 228.4622733],
            [40076544269, 745249964.8, 7189466.438, 47447.26470, 226.1030244, 1]);

        // The logarithm exists for each positive number, also for a subnormal one.
        return rational + TwoOverPi * (J0(x) * ElementaryMath.Log(x));
    }

    private static Number Y1(double x)
    {
        // Excel multiplies by the number, and the product of a subnormal number is 0.
        if (double.IsSubnormal(x))
            return 0;

        if (x >= MinLarge)
        {
            return GetWave(x, PhaseOfOrder1,
                [1, 0.183105E-2, -0.3516396496E-4, 0.2457520174E-5, -0.240337019E-6],
                PhaseCorrectionOfOrder1,
                isSecondKind: true);
        }

        Number number = x;
        var rational = GetRational(number * number,
            [-0.4900604943E+13, 0.1275274390E+13, -0.5153438139E+11, 0.7349264551E+9, -0.4237922726E+7, 0.8511937935E+4],
            [0.2499580570E+14, 0.4244419664E+12, 0.3733650367E+10, 0.2245904002E+8, 0.1020426050E+6, 0.3549632885E+3, 1],
            x);
        return rational + TwoOverPi * (J1(x) * ElementaryMath.Log(x) - 1 / number);
    }

    private static Number I0(Number x)
    {
        if (x.Value < MinLargeModified)
        {
            var ratio = x / MinLargeModified;
            return GetPolynomial(ratio * ratio, [1, 3.5156229, 3.0899424, 1.2067492, 0.2659732, 0.0360768, 0.0045813]);
        }

        return GetLargeFactor(x) * GetPolynomial(MinLargeModified / x,
            [0.39894228, 0.01328592, 0.00225319, -0.00157565, 0.00916281, -0.02057706, 0.02635537, -0.01647633, 0.00392377]);
    }

    private static Number I1(Number x)
    {
        if (x.Value < MinLargeModified)
        {
            var ratio = x / MinLargeModified;
            return x * GetPolynomial(ratio * ratio, [0.5, 0.87890594, 0.51498869, 0.15084934, 0.02658733, 0.00301532, 0.00032411]);
        }

        return GetLargeFactor(x) * GetPolynomial(MinLargeModified / x,
            [0.39894228, -0.03988024, -0.00362018, 0.00163801, -0.01031555, 0.02282967, -0.02895312, 0.01787654, -0.00420059]);
    }

    private static Number K0(Number x)
    {
        if (x.Value > 2)
        {
            return RegisterMath.Exp(-x.Value) / (Number)RegisterMath.Sqrt(x.Value) * GetPolynomial(2 / x,
                [1.25331414, -0.07832358, 0.02189568, -0.01062446, 0.00587872, -0.00251540, 0.00053208]);
        }

        Number logarithm = ElementaryMath.Log((x / 2).Value);
        return GetPolynomial(x * x / 4, [-0.57721566, 0.42278420, 0.23069756, 0.03488590, 0.00262698, 0.00010750, 0.00000740]) -
               logarithm * I0(x);
    }

    private static Number K1(Number x)
    {
        if (x.Value > 2)
        {
            return RegisterMath.Exp(-x.Value) / (Number)RegisterMath.Sqrt(x.Value) * GetPolynomial(2 / x,
                [1.25331414, 0.23498619, -0.03655620, 0.01504268, -0.00780353, 0.00325614, -0.00068245]);
        }

        Number logarithm = ElementaryMath.Log((x / 2).Value);
        return logarithm * I1(x) +
               1 / x * GetPolynomial(x * x / 4, [1, 0.15443144, -0.67278579, -0.18156897, -0.01919402, -0.00110404, -0.00004686]);
    }

    private static ReadOnlySpan<double> PhaseCorrectionOfOrder1 =>
        [0.04687499995, -0.2002690873E-3, 0.8449199096E-5, -0.88228987E-6, 0.105787412E-6];

    /// <summary>
    /// The factor <c>exp(x)/sqrt(x)</c> of the functions I for a large number.
    /// </summary>
    private static Number GetLargeFactor(Number x) => RegisterMath.Exp(x.Value) / (Number)RegisterMath.Sqrt(x.Value);

    private static Number GetRational(Number square, ReadOnlySpan<double> numerator, ReadOnlySpan<double> denominator, double factor = 1)
    {
        return factor * GetPolynomial(square, numerator) / GetPolynomial(square, denominator);
    }

    /// <summary>
    /// The functions J and Y for a large number. They are waves with an amplitude that gets smaller.
    /// </summary>
    private static Number GetWave(Number x, double phase, ReadOnlySpan<double> amplitude, ReadOnlySpan<double> correction, bool isSecondKind)
    {
        var (sin, cos) = CircularMath.SinCos((x - phase).Value);
        var ratio = MinLarge / x;
        var square = ratio * ratio;
        var (first, second) = isSecondKind ? (sin, cos) : (cos, sin);
        var leading = first * GetPolynomial(square, amplitude);

        // The order of the factors is different for the function J of the order 0. It can change the last digit.
        var factor = GetPolynomial(square, correction);
        var trailing = !isSecondKind && phase == PhaseOfOrder0
            ? ratio * second * factor
            : second * factor * ratio;
        return RegisterMath.Sqrt((TwoOverPi / x).Value) * (isSecondKind ? leading + trailing : leading - trailing);
    }

    private static Number GetPolynomial(Number x, ReadOnlySpan<double> coefficients) => RegisterMath.GetPolynomial(coefficients, x.Value);

    #endregion

    #region Higher orders

    /// <summary>
    /// The recurrence 9.1.27 or 9.6.26 from the orders 0 and 1.
    /// </summary>
    private static double GetHigherOrder(CalcContext ctx, Number x, int order, Number previous, Number current, bool isModified)
    {
        // The function K is 0 for each order if both start values are 0.
        if (previous.Value == 0 && current.Value == 0)
            return 0;

        var factor = 2 / x;
        for (var k = 1; k < order && double.IsFinite(current.Value); ++k)
        {
            ctx.ThrowIfCancelled();
            var step = k * factor * current;
            (previous, current) = (current, isModified ? previous + step : step - previous);
        }

        return current.Value;
    }

    // The recurrence is not stable upward if the order is more than the number. Downward, a start with any numbers gives a
    // multiple of the function after some steps.
    private const double LargeNumber = 1E+10;
    private const double SmallNumber = 1E-10;

    /// <summary>
    /// The function J of an order that is not less than the number.
    /// </summary>
    private static double GetJOfLargeOrder(CalcContext ctx, Number x, int order)
    {
        var start = 2 * (int)((order + Math.Floor(Math.Sqrt(40d * order))) / 2);
        var factor = 2 / x;
        Number next = 0;
        Number current = 1;
        Number result = 0;
        Number sum = 0;
        for (var k = start; k > 0; --k)
        {
            ctx.ThrowIfCancelled();
            (next, current) = (current, k * factor * current - next);
            if (double.IsNaN(current.Value))
                return double.NaN;

            if (Math.Abs(current.Value) > LargeNumber)
            {
                current *= SmallNumber;
                next *= SmallNumber;
                result *= SmallNumber;
                sum *= SmallNumber;
                if (k < order && result.Value == 0 && IsBounded(factor, start))
                    return 0;
            }

            // 9.1.46: J0 + 2*(J2 + J4 + ...) = 1
            if (k % 2 != 0)
                sum += current;

            if (k == order)
                result = next;
        }

        return (result / (2 * sum - current)).Value;
    }

    private static double GetIOfHigherOrder(CalcContext ctx, Number x, int order)
    {
        // The steps for a subnormal number are too large.
        if (x.Value == 0)
            return double.NaN;

        var start = 2 * (order + (int)Math.Sqrt(40d * order));
        var factor = 2 / x;
        Number next = 0;
        Number current = 1;
        Number result = 0;
        for (var k = start; k > 0; --k)
        {
            ctx.ThrowIfCancelled();
            (next, current) = (current, next + k * factor * current);
            if (!double.IsFinite(current.Value))
                return double.NaN;

            if (current.Value > LargeNumber)
            {
                current *= SmallNumber;
                next *= SmallNumber;
                result *= SmallNumber;
                if (k < order && result.Value == 0 && IsBounded(factor, start))
                    return 0;
            }

            if (k == order)
                result = next;
        }

        return (result * (I0(x) / current)).Value;
    }

    /// <summary>
    /// Are all numbers of a downward recurrence finite? A result that is 0 then stays 0, so the other steps are not necessary.
    /// </summary>
    private static bool IsBounded(Number factor, int start) => (start * factor).Value < LargeNumber;

    #endregion

    /// <summary>
    /// A number that has the two roundings of <see cref="RegisterMath"/> after each operation. A subnormal number is 0.
    /// </summary>
    private readonly struct Number
    {
        private Number(double value) => Value = XLMath.ToZeroIfSubnormal(value);

        internal double Value { get; }

        public static implicit operator Number(double value) => new(value);

        public static Number operator +(Number x, Number y) => RegisterMath.Add(x.Value, y.Value);

        public static Number operator -(Number x, Number y) => RegisterMath.Subtract(x.Value, y.Value);

        public static Number operator *(Number x, Number y) => RegisterMath.Multiply(x.Value, y.Value);

        public static Number operator /(Number x, Number y) => RegisterMath.Divide(x.Value, y.Value);
    }
}
