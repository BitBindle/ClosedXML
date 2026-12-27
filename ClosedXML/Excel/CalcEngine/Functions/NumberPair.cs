using System;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// A number with about 100 bits. It is the sum of two numbers.
/// </summary>
/// <param name="High">The nearest <see cref="double"/>.</param>
/// <param name="Low">The other bits.</param>
internal readonly record struct NumberPair(double High, double Low)
{
    /// <summary>
    /// The natural logarithm of 2.
    /// </summary>
    internal static NumberPair LogOfTwo => new(0.6931471805599453, 2.3190468138462996E-17);

    public static implicit operator NumberPair(double value) => new(value, 0);

    /// <summary>
    /// The exact sum of two numbers.
    /// </summary>
    internal static NumberPair Sum(double x, double y)
    {
        var sum = x + y;
        var part = sum - x;
        return new NumberPair(sum, x - (sum - part) + (y - part));
    }

    public static NumberPair operator -(NumberPair x) => new(-x.High, -x.Low);

    public static NumberPair operator +(NumberPair x, NumberPair y)
    {
        var sum = Sum(x.High, y.High);
        return Sum(sum.High, sum.Low + (x.Low + y.Low));
    }

    public static NumberPair operator -(NumberPair x, NumberPair y) => x + -y;

    public static NumberPair operator *(NumberPair x, NumberPair y)
    {
        var product = x.High * y.High;
        var error = Math.FusedMultiplyAdd(x.High, y.High, -product);
        return Sum(product, error + (x.High * y.Low + x.Low * y.High));
    }

    public static NumberPair operator /(NumberPair x, NumberPair y)
    {
        var quotient = x.High / y.High;
        var rest = Math.FusedMultiplyAdd(-quotient, y.High, x.High) + x.Low - quotient * y.Low;
        return Sum(quotient, rest / y.High);
    }

    internal NumberPair Sqrt()
    {
        var root = Math.Sqrt(High);
        return root == 0 ? 0 : Sum(root, (Math.FusedMultiplyAdd(-root, root, High) + Low) / (2 * root));
    }

    /// <summary>
    /// Round the number to the 64 bits of a register.
    /// </summary>
    internal NumberPair To64Bits()
    {
        if (Low == 0 || !double.IsFinite(High))
            return this;

        // A number that is a little nearer to zero than a power of 2 has a smaller exponent than the power.
        var exponent = Math.ILogB(High);
        if (High > 0 != Low > 0 && Math.Abs(High) == Math.ScaleB(1, exponent))
            exponent--;

        const int bitCount = 64;
        var lastBit = Math.ScaleB(1, exponent - bitCount + 1);
        if (lastBit == 0)
            return this;

        return Sum(High, Math.Round(Low / lastBit) * lastBit);
    }
}
