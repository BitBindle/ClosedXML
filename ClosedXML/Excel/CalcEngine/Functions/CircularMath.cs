using System;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// The circular functions of Excel for Windows for an angle below <see cref="MathTrig.MaxAngle"/>.
/// </summary>
/// <remarks>
/// Excel for Windows removes the quarters of a circle from the angle with a value of pi that has only 64 bits. The error grows with the
/// angle, and the functions of <see cref="Math"/> do not have it. For example, the 12th digit of <c>SIN(1E8)</c>
/// is different. Excel for Mac has the functions of <see cref="Math"/>.
/// <para>
/// Excel calculates the sine and the cosine from the tangent of the rest of the angle. Each step has 64 bits. Only the result has
/// the 53 bits of a <see cref="double"/>.
/// </para>
/// </remarks>
internal static class CircularMath
{
    /// <summary>
    /// Excel does not calculate the cosine of a smaller angle. The result is 1, also if the nearest number is less than 1. The
    /// sine of such an angle is the angle.
    /// </summary>
    private const double MinAngle = 1d / (1 << 26);

    internal static double Sin(double angle) => SinCos(angle).Sin;

    internal static double Cos(double angle) => SinCos(angle).Cos;

    internal static double Tan(double angle)
    {
        var (tangent, quarter) = GetTangent(Math.Abs(angle));
        if ((quarter & 1) != 0)
            tangent = -(1 / tangent);

        var result = RegisterMath.Round(tangent);
        return angle < 0 ? -result : result;
    }

    internal static (double Sin, double Cos) SinCos(double angle)
    {
        if (Math.Abs(angle) < MinAngle)
            return (angle, 1);

        var (tangent, quarter) = GetTangent(Math.Abs(angle));
        var square = (tangent * tangent).To64Bits();
        var divisor = (1 + square).To64Bits();
        var sin = RegisterMath.Round((square / divisor).To64Bits().Sqrt());
        var cos = RegisterMath.Round((1 / divisor).To64Bits().Sqrt());
        if (tangent.High < 0)
            sin = -sin;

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
    /// Remove the quarters of a circle from an angle, and get the tangent of the rest.
    /// </summary>
    private static (NumberPair Tangent, long Quarter) GetTangent(double size)
    {
        // A number that is not finite has no quarter.
        if (!double.IsFinite(size))
            return (double.NaN, 0);

        var quarter = (long)Math.Round(size * (2 / Math.PI));
        var rest = RemoveQuarters(size, quarter);
        return ((GetSine(rest) / GetCosine(rest)).To64Bits(), quarter);
    }

    /// <summary>
    /// Subtract the quarters of a circle. The result is from about -pi/4 to pi/4.
    /// </summary>
    private static NumberPair RemoveQuarters(double size, long quarter)
    {
        // The parts of pi/2 with 64 bits. Each part has at most 26 bits, so its product with a quarter is exact.
        const ulong halfPi = 0xC90FDAA22168C235;
        const double unit = 1d / (1L << 62) / 2;
        const double highPart = (halfPi >> 38 << 38) * unit;
        const double middlePart = ((halfPi >> 12 & ((1 << 26) - 1)) << 12) * unit;
        const double lowPart = (halfPi & ((1 << 12) - 1)) * unit;

        // The first difference is exact, because the two numbers are nearly equal.
        var rest = NumberPair.Sum(size - quarter * highPart, -quarter * middlePart);
        var sum = NumberPair.Sum(rest.High, -quarter * lowPart);
        return NumberPair.Sum(sum.High, sum.Low + rest.Low);
    }

    /// <summary>
    /// The Taylor series <c>x - x^3/6 + x^5/120 - ...</c> for an angle from about -pi/4 to pi/4.
    /// </summary>
    internal static NumberPair GetSine(NumberPair x)
    {
        // The numbers 1/6 and 1/120.
        var sixth = new NumberPair(0.16666666666666666, 9.25185853854297E-18);
        var next = new NumberPair(0.008333333333333333, 1.1564823173178714E-19);
        var square = x * x;
        var factor = next * NumberPair.Sum(1, -GetTail(square.High, 7));
        return x - x * (square * (sixth - square * factor));
    }

    /// <summary>
    /// The Taylor series <c>1 - x^2/2 + x^4/24 - ...</c> for an angle from about -pi/4 to pi/4.
    /// </summary>
    internal static NumberPair GetCosine(NumberPair x)
    {
        // The number 1/24.
        var next = new NumberPair(0.041666666666666664, 2.3129646346357427E-18);
        var square = x * x;
        var factor = next * NumberPair.Sum(1, -GetTail(square.High, 6));
        return 1 - square * (0.5 - square * factor);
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
}
