using System;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// The circular functions of Excel for Windows for an angle below <see cref="MathTrig.MaxAngle"/>.
/// </summary>
/// <remarks>
/// Excel for Windows removes the quarters of a circle from the angle with a value of pi that has only 64 bits. The error grows with the
/// angle, and the functions of <see cref="Math"/> do not have it. For example, the 12th digit of <c>SIN(1E8)</c>
/// is different. The other steps of Excel have 64 bits. They change the last digit of about one result in 1000, and this class
/// does not have them. Excel for Mac has the functions of <see cref="Math"/>.
/// </remarks>
internal static class CircularMath
{
    /// <summary>
    /// Excel does not calculate the cosine of a smaller angle. The result is 1, also if the nearest number is less than 1.
    /// </summary>
    private const double MinAngleOfCosine = 1d / (1 << 26);

    internal static double Sin(double angle) => SinCos(angle).Sin;

    internal static double Cos(double angle) => SinCos(angle).Cos;

    internal static double Tan(double angle)
    {
        var (sin, cos) = GetParts(angle);
        return Divide(sin, cos);
    }

    internal static (double Sin, double Cos) SinCos(double angle)
    {
        if (Math.Abs(angle) < MinAngleOfCosine)
            return (angle, 1);

        var (sin, cos) = GetParts(angle);
        return (sin.High, cos.High);
    }

    private static (Pair Sin, Pair Cos) GetParts(double angle)
    {
        // A number that is not finite has no quarter.
        if (!double.IsFinite(angle))
            return (new Pair(double.NaN, 0), new Pair(double.NaN, 0));

        var size = Math.Abs(angle);
        var quarter = (long)Math.Round(size * (2 / Math.PI));
        var rest = RemoveQuarters(size, quarter);
        var sin = GetSine(rest);
        var cos = GetCosine(rest);
        (sin, cos) = (quarter & 3) switch
        {
            0 => (sin, cos),
            1 => (cos, -sin),
            2 => (-sin, -cos),
            _ => (-cos, sin)
        };
        return (angle < 0 ? -sin : sin, cos);
    }

    /// <summary>
    /// Subtract the quarters of a circle. The result is from about -pi/4 to pi/4.
    /// </summary>
    private static Pair RemoveQuarters(double size, long quarter)
    {
        // The parts of pi/2 with 64 bits. Each part has at most 26 bits, so its product with a quarter is exact.
        const ulong halfPi = 0xC90FDAA22168C235;
        const double unit = 1d / (1L << 62) / 2;
        const double highPart = (halfPi >> 38 << 38) * unit;
        const double middlePart = ((halfPi >> 12 & ((1 << 26) - 1)) << 12) * unit;
        const double lowPart = (halfPi & ((1 << 12) - 1)) * unit;

        // The first difference is exact, because the two numbers are nearly equal.
        var rest = Pair.Sum(size - quarter * highPart, -quarter * middlePart);
        var sum = Pair.Sum(rest.High, -quarter * lowPart);
        return Pair.Sum(sum.High, sum.Low + rest.Low);
    }

    /// <summary>
    /// The Taylor series <c>x - x^3/6 + x^5/120 - ...</c>.
    /// </summary>
    private static Pair GetSine(Pair x)
    {
        const double sixth = 1d / 6;

        // The number 1/6 minus the nearest double.
        const double errorOfSixth = 9.25185853854297E-18;
        var square = x * x;
        var factor = Pair.Sum(-sixth, GetTail(square.High, 5) / 6);
        var tail = x * (square * new Pair(factor.High, factor.Low - errorOfSixth));
        return x + tail;
    }

    /// <summary>
    /// The Taylor series <c>1 - x^2/2 + x^4/24 - ...</c>.
    /// </summary>
    private static Pair GetCosine(Pair x)
    {
        var square = x * x;
        return new Pair(1, 0) + square * Pair.Sum(-0.5, GetTail(square.High, 4) / 2);
    }

    /// <summary>
    /// The terms <c>x^2/(n*(n-1)) - x^4/(n*(n-1)*(n+1)*(n+2)) + ...</c> of a Taylor series.
    /// </summary>
    private static double GetTail(double square, int n)
    {
        const int termCount = 8;
        var tail = 0d;
        for (var i = n + 2 * (termCount - 1); i >= n; i -= 2)
            tail = square * (1 - tail) / (i * (i - 1));

        return tail;
    }

    private static double Divide(Pair x, Pair y)
    {
        var quotient = x.High / y.High;
        var error = Math.FusedMultiplyAdd(-quotient, y.High, x.High) + x.Low - quotient * y.Low;
        return quotient + error / y.High;
    }

    /// <summary>
    /// A number with about 106 bits. It is the sum of two numbers.
    /// </summary>
    /// <param name="High">The nearest <see cref="double"/>.</param>
    /// <param name="Low">The other bits.</param>
    private readonly record struct Pair(double High, double Low)
    {
        /// <summary>
        /// The exact sum of two numbers.
        /// </summary>
        internal static Pair Sum(double x, double y)
        {
            var sum = x + y;
            var part = sum - x;
            return new Pair(sum, x - (sum - part) + (y - part));
        }

        public static Pair operator -(Pair x) => new(-x.High, -x.Low);

        public static Pair operator +(Pair x, Pair y)
        {
            var sum = Sum(x.High, y.High);
            return Sum(sum.High, sum.Low + (x.Low + y.Low));
        }

        public static Pair operator *(Pair x, Pair y)
        {
            var product = x.High * y.High;
            var error = Math.FusedMultiplyAdd(x.High, y.High, -product);
            return Sum(product, error + (x.High * y.Low + x.Low * y.High));
        }
    }
}
