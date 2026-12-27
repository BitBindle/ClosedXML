using System;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// The arithmetic of the operators and the functions of Excel for Windows. Excel rounds the result of each operation two times: at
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
        if (IsBelowNormal(product))
            return product;

        if (IsErrorTooSmall(product))
            return Math.ScaleB(Multiply(Math.ScaleB(x, ScaleOfSmallResult), y), -ScaleOfSmallResult);

        return RoundAgain(product, Math.FusedMultiplyAdd(x, y, -product));
    }

    internal static double Divide(double x, double y)
    {
        var quotient = x / y;
        if (IsBelowNormal(quotient))
            return quotient;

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
    /// The exponential function. Excel calculates the power <c>2^(x*log2(e))</c>, and each step has only 64 bits. The error of the
    /// exponent changes the last digit of many results that are very large or very small.
    /// </summary>
    internal static double Exp(double x)
    {
        // A result below the smallest normal number has fewer digits, so the error is not visible.
        const double minNormal = -708.39;
        const double maxFinite = 709.79;
        if (x is not (>= minNormal and <= maxFinite) || x == 0)
            return Math.Exp(x);

        var log2E = new NumberPair(1.4426950408889634, 2.0355273740931033E-17).To64Bits();
        var exponent = (x * log2E).To64Bits();
        var whole = Math.Round(exponent.High);
        var fraction = NumberPair.Sum(exponent.High - whole, exponent.Low);

        // Excel calculates the reciprocal of the power for a negative fraction.
        var isNegative = fraction.High < 0;
        var power = (1 + GetPowerMinusOne(isNegative ? -fraction : fraction).To64Bits()).To64Bits();
        var result = isNegative ? (1 / power).To64Bits() : power;
        return Math.ScaleB(result.High, (int)whole);

        // The Taylor series of 2^value-1 for a value up to 1/2.
        static NumberPair GetPowerMinusOne(NumberPair value)
        {
            var term = value * NumberPair.LogOfTwo;

            // The terms after the ninth one are so small that a double has enough digits.
            const int termCount = 22;
            const int pairCount = 9;
            var tail = 1d;
            for (var i = termCount; i > pairCount; i--)
                tail = 1 + term.High / i * tail;

            NumberPair sum = tail;
            for (var i = pairCount; i > 1; i--)
                sum = 1 + term / i * sum;

            return term * sum;
        }
    }

    /// <summary>
    /// The value of <c>exp(x-term1-term2)</c>. Two factors have the digits that the subtractions lose.
    /// </summary>
    internal static double ExpOfDifference(double x, double term1, double term2)
    {
        var difference = Subtract(Subtract(x, term1, out var error1), term2, out var error2);
        return Multiply(Multiply(Exp(difference), Exp(error1)), Exp(error2));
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
            return ElementaryMath.Log(Add(1, x));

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

        var exponential = Exp(x);
        var difference = Subtract(exponential, 1);
        return Math.Abs(x) < 1 ? Divide(Multiply(difference, x), ElementaryMath.Log(exponential)) : difference;
    }

    /// <summary>
    /// The value of a polynomial. The coefficient of the lowest power is the first.
    /// </summary>
    internal static double GetPolynomial(ReadOnlySpan<double> coefficients, double x)
    {
        var result = coefficients[^1];
        for (var i = coefficients.Length - 2; i >= 0; --i)
            result = Add(Multiply(result, x), coefficients[i]);

        return result;
    }

    /// <summary>
    /// The value of <c>0.5+(0.5-x)</c>. Excel uses it as the other tail of a distribution.
    /// </summary>
    internal static double GetComplement(double x) => Add(0.5, Subtract(0.5, x));

    /// <summary>
    /// Subtract a number, and get the part of the exact difference that the result does not have.
    /// </summary>
    internal static double Subtract(double x, double y, out double error)
    {
        var difference = Subtract(x, y);
        error = Math.Abs(x) >= Math.Abs(y) ? x - difference - y : -y - difference + x;
        return difference;
    }

    /// <summary>
    /// Round the sum of two numbers to 64 bits and then to 53 bits.
    /// </summary>
    internal static double Round(NumberPair value) => RoundAgain(value.High, value.Low);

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
    /// Has the exact number fewer than 53 bits? Then it has one rounding, because the second one drops many bits of the register.
    /// </summary>
    private static bool IsBelowNormal(double number)
    {
        const double minNormal = 2.2250738585072014E-308;
        return Math.Abs(number) <= minNormal;
    }

    /// <summary>
    /// Is the error of a number not a normal number? A quotient has its error from the dividend.
    /// </summary>
    private static bool IsErrorTooSmall(double number)
    {
        const double minNumber = 1E-290;
        return Math.Abs(number) < minNumber && number != 0;
    }

    /// <summary>
    /// A value that stays in a register with 64 bits between two operations.
    /// </summary>
    /// <param name="High">The nearest <see cref="double"/>. It is the value that Excel stores.</param>
    /// <param name="Low">The other bits.</param>
    internal readonly record struct Register(double High, double Low)
    {
        internal Register Add(double value)
        {
            var sum = High + value;
            if (sum == 0)
                return new Register(Low, 0);

            if (!double.IsFinite(sum))
                return new Register(sum, 0);

            var part = sum - High;
            var rest = High - (sum - part) + (value - part) + Low;

            // The register keeps 11 bits more than a double.
            const int registerBits = 63;
            var lastBit = Math.ScaleB(1, Math.ILogB(sum) - registerBits);
            rest = Math.Round(rest / lastBit) * lastBit;
            var high = sum + rest;
            return new Register(high, sum - high + rest);
        }
    }
}
