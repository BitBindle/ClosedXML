using System;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// The arithmetic of some functions of Excel for Windows. These functions round the result of each operation two times: at
/// first to the 64 bits of a register, and then to the 53 bits of a <see cref="double"/>.
/// </summary>
/// <remarks>
/// The result is the usual one, except for a value that is nearly in the middle between two numbers. The first rounding moves
/// such a value to the middle. The second one goes to the even number, although the other number can be nearer.
/// </remarks>
internal static class RegisterMath
{
    internal static double Add(double x, double y)
    {
        var sum = x + y;

        // The error of a sum is always a double.
        var part = sum - x;
        return RoundAgain(sum, x - (sum - part) + (y - part));
    }

    internal static double Subtract(double x, double y) => Add(x, -y);

    internal static double Multiply(double x, double y)
    {
        var product = x * y;
        if (IsErrorTooSmall(product))
            return Math.ScaleB(Multiply(Math.ScaleB(x, ScaleOfSmallResult), y), -ScaleOfSmallResult);

        return RoundAgain(product, Math.FusedMultiplyAdd(x, y, -product));
    }

    internal static double Divide(double x, double y)
    {
        var quotient = x / y;
        if (IsErrorTooSmall(quotient) || IsErrorTooSmall(x))
            return Math.ScaleB(Divide(Math.ScaleB(x, ScaleOfSmallResult), y), -ScaleOfSmallResult);

        return RoundAgain(quotient, Math.FusedMultiplyAdd(-quotient, y, x) / y);
    }

    internal static double Sqrt(double x)
    {
        if (IsErrorTooSmall(x))
            return Math.ScaleB(Sqrt(Math.ScaleB(x, ScaleOfSmallResult)), -ScaleOfSmallResult / 2);

        var root = Math.Sqrt(x);
        return RoundAgain(root, Math.FusedMultiplyAdd(-root, root, x) / (2 * root));
    }

    /// <summary>
    /// The natural logarithm of <c>1+x</c>. Excel uses the series of the inverse hyperbolic tangent for a small number.
    /// </summary>
    internal static double LogOnePlus(double x)
    {
        const double epsilon = 1d / (1L << 52);
        const double maxSeries = 0.375;
        var size = Math.Abs(x);
        if (double.IsSubnormal(x))
            return 0;

        if (size <= 2 * epsilon)
            return Multiply(x, Subtract(1, x / 2));

        if (size >= maxSeries)
            return Math.Log(Add(1, x));

        // ln(1+x) is 2*atanh(x/(2+x)).
        var ratio = Divide(x, Add(2, x));
        return 2 * Add(ratio, GetInverseTangentTail(ratio));
    }

    /// <summary>
    /// The terms <c>x^3/3 + x^5/5 + ...</c> of the inverse hyperbolic tangent. They do not include the first term.
    /// </summary>
    internal static double GetInverseTangentTail(double x)
    {
        var square = Multiply(x, x);
        var term = x;
        var tail = 0d;
        for (var i = 1; ; i++)
        {
            term = Multiply(term, Multiply(square, (2d * i - 1) / (2d * i + 1)));
            var next = Add(tail, term);
            if (next == tail)
                return tail;

            tail = next;
        }
    }

    /// <summary>
    /// The value of <c>exp(x)-1</c>. The quotient with the logarithm removes the rounding error of the exponential function.
    /// </summary>
    internal static double ExpMinusOne(double x)
    {
        const double epsilon = 1d / (1L << 52);
        if (Math.Abs(x) <= epsilon)
            return x;

        var exponential = Math.Exp(x);
        var difference = Subtract(exponential, 1);
        return Math.Abs(x) < 1 ? Divide(Multiply(difference, x), Math.Log(exponential)) : difference;
    }

    /// <summary>
    /// Get the result of the two roundings.
    /// </summary>
    /// <param name="rounded">The nearest double of the exact value. For the middle of two numbers, it is the even one.</param>
    /// <param name="error">The exact value minus <paramref name="rounded"/>.</param>
    private static double RoundAgain(double rounded, double error)
    {
        // An even number stays, because the second rounding goes to the even number.
        var isEven = (BitConverter.DoubleToInt64Bits(rounded) & 1) == 0;
        if (isEven || error == 0 || !double.IsFinite(error))
            return rounded;

        // The first rounding moves a value to the middle if the distance is not more than half of the last of the 64 bits.
        const double minError = 1 - 1d / (1 << 11);
        var size = Math.Abs(rounded);
        var isAbove = error > 0 == rounded > 0;
        var neighbor = isAbove ? Math.BitIncrement(size) : Math.BitDecrement(size);

        // The number after the largest one is infinite. The distance to it is the distance to the number before.
        var distance = double.IsInfinity(neighbor) ? size - Math.BitDecrement(size) : Math.Abs(neighbor - size);
        return Math.Abs(error) >= distance / 2 * minError ? Math.CopySign(neighbor, rounded) : rounded;
    }

    /// <summary>
    /// The exponent of the factor for a result that is too small to calculate its error.
    /// </summary>
    private const int ScaleOfSmallResult = 200;

    /// <summary>
    /// Is the error of a number not a normal number? A quotient has its error from the dividend.
    /// </summary>
    private static bool IsErrorTooSmall(double number)
    {
        const double minNumber = 1E-290;
        return Math.Abs(number) < minNumber && number != 0;
    }
}
