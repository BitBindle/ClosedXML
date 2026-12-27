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
        return RoundAgain(product, Math.FusedMultiplyAdd(x, y, -product));
    }

    internal static double Divide(double x, double y)
    {
        var quotient = x / y;
        return RoundAgain(quotient, Math.FusedMultiplyAdd(-quotient, y, x) / y);
    }

    internal static double Sqrt(double x)
    {
        var root = Math.Sqrt(x);
        return RoundAgain(root, Math.FusedMultiplyAdd(-root, root, x) / (2 * root));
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
        var neighbor = error > 0 == rounded > 0 ? Math.BitIncrement(Math.Abs(rounded)) : Math.BitDecrement(Math.Abs(rounded));
        neighbor = Math.CopySign(neighbor, rounded);
        return Math.Abs(error) >= Math.Abs(neighbor - rounded) / 2 * minError ? neighbor : rounded;
    }
}
