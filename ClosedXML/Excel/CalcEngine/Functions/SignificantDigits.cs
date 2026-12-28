using System;
using System.Globalization;
using System.Numerics;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// The first 15 significant digits of a number that is not zero. Excel uses these digits and not the binary fraction for
/// rounding, so <c>ROUND(1.005,2)</c> is <c>1.01</c>.
/// </summary>
/// <remarks>
/// Excel calculates the digits with 64 bits, see <see cref="RegisterNumber"/>. It has different steps for the nearest digits and
/// for a round in one direction.
/// </remarks>
internal readonly struct SignificantDigits
{
    /// <summary>
    /// The number of significant digits.
    /// </summary>
    internal const int Count = 15;

    private const long MaxDigits = 1_000_000_000_000_000;

    private static readonly long[] PowersOf10 =
    [
        1, 10, 100, 1_000, 10_000, 100_000, 1_000_000, 10_000_000, 100_000_000, 1_000_000_000, 10_000_000_000,
        100_000_000_000, 1_000_000_000_000, 10_000_000_000_000, 100_000_000_000_000, MaxDigits
    ];

    /// <summary>
    /// The fraction 0.1 with 64 bits. A smaller fraction starts with a zero.
    /// </summary>
    private const ulong TenthOfFraction = ulong.MaxValue / 10 + 1;

    /// <summary>
    /// The half of the last digit for a number of digits. The fractions have 64 bits. Excel removes the other bits.
    /// </summary>
    private static readonly ulong[] HalfDigits = GetHalfDigits();

    private readonly bool _isNegative;

    /// <summary>
    /// The digits as a whole number. The number is this number times <c>10^(Magnitude - Count + 1)</c>.
    /// </summary>
    private readonly long _digits;

    private SignificantDigits(bool isNegative, long digits, int magnitude)
    {
        _isNegative = isNegative;
        _digits = digits;
        Magnitude = magnitude;
    }

    /// <summary>
    /// The exponent of the power of 10 of the first digit.
    /// </summary>
    internal int Magnitude { get; }

    private static ulong[] GetHalfDigits()
    {
        // A number has at most one zero before the first digit.
        var halves = new ulong[Count + 2];
        var half = 1UL << 63;
        for (var i = 0; i < halves.Length; i++, half /= 10)
            halves[i] = half;

        return halves;
    }

    /// <summary>
    /// Read the digits of a finite number that is not zero. <c>ROUND</c>, <c>TEXT</c> and the text of a number use these digits.
    /// </summary>
    /// <remarks>
    /// Excel adds a half of the last digit to the fraction and then removes the other digits. The fraction has 64 bits, so the
    /// result for a number near a half can be a little different from the exact result.
    /// </remarks>
    internal static SignificantDigits Read(double value)
    {
        const int maxWholeBits = 16;
        var number = RegisterNumber.From(Math.Abs(value));
        var wholeBits = number.Exponent + 64;
        return wholeBits is > 0 and <= maxWholeBits
            ? ReadWithWholePart(value < 0, number.Bits >> -number.Exponent, number.Bits << wholeBits)
            : ReadScaled(value < 0, number, wholeBits);
    }

    /// <summary>
    /// Get a number with only the 15 digits that Excel shows. A zero and a number that is not normal do not change.
    /// </summary>
    internal static double Limit(double number) => double.IsNormal(number) ? Read(number).ToDouble() : number;

    private static SignificantDigits ReadWithWholePart(bool isNegative, ulong whole, ulong fraction)
    {
        var magnitude = GetMagnitude(whole);
        var sum = fraction + HalfDigits[Count - 1 - magnitude];
        if (sum < fraction)
            magnitude = GetMagnitude(++whole);

        return new SignificantDigits(isNegative, (long)AppendDigits(whole, sum, Count - 1 - magnitude), magnitude);

        static int GetMagnitude(ulong whole)
        {
            var magnitude = 0;
            for (; whole >= 10; whole /= 10)
                magnitude++;

            return magnitude;
        }
    }

    private static SignificantDigits ReadScaled(bool isNegative, RegisterNumber number, int binaryExponent)
    {
        // Scale the number to a fraction. The estimate of the exponent can be too small by 1.
        var exponent = -GetDecimalExponent(-binaryExponent);
        number = number.MultiplyByPowerOf10(-exponent);
        if (number.Exponent > -64)
        {
            number = number.MultiplyByPowerOf10(-1);
            exponent++;
        }

        // The scaled number is more than 0.049, so it starts with a maximum of one zero.
        var fraction = number.Bits >> (-64 - number.Exponent);
        var zeros = fraction < TenthOfFraction ? 1 : 0;
        var sum = fraction + HalfDigits[Count + zeros];
        if (sum < fraction)
        {
            // The number is a little less than 1. Excel does not round it up to 1 if it scaled the number.
            if (exponent == 0)
                return new SignificantDigits(isNegative, MaxDigits / 10, 0);

            sum = ulong.MaxValue;
        }

        ulong first;
        do
        {
            first = Math.BigMul(sum, 10, out sum);
            exponent--;
        }
        while (first == 0);

        return new SignificantDigits(isNegative, (long)AppendDigits(first, sum, Count - 1), exponent);
    }

    private static ulong AppendDigits(ulong digits, ulong fraction, int count)
    {
        for (var i = 0; i < count; i++)
            digits = digits * 10 + Math.BigMul(fraction, 10, out fraction);

        return digits;
    }

    /// <summary>
    /// Get the estimate of Excel for the decimal exponent. It rounds down.
    /// </summary>
    private static int GetDecimalExponent(int binaryExponent)
    {
        // The factor is the logarithm of 10 with the base 2.
        const int factor = 33219;
        var (quotient, rest) = Math.DivRem(binaryExponent * 10000, factor);
        return rest < 0 ? quotient - 1 : quotient;
    }

    /// <summary>
    /// Read the digits of a finite number that is not zero. The functions that round in one direction, e.g. <c>ROUNDUP</c>, use
    /// these digits.
    /// </summary>
    /// <param name="value">The number.</param>
    /// <param name="longNumber">
    /// The size of the number with 16 digits. Excel first rounds a few numbers near 1E-146 and 1E-292 to 16 digits. It is
    /// <c>NaN</c> for each other number.
    /// </param>
    internal static SignificantDigits ReadDirected(double value, out double longNumber)
    {
        var digits = ReadWithEstimate(value);
        if (digits._digits < MaxDigits)
        {
            longNumber = double.NaN;
            return digits;
        }

        longNumber = Math.Abs(digits.ToDoubleWithZeros());
        return Read(Math.CopySign(longNumber, value));
    }

    /// <summary>
    /// Read the digits of a finite number that is not zero. The operators for a comparison use these digits. The result has 16
    /// digits for a few numbers near 1E-146 and 1E-292.
    /// </summary>
    internal static SignificantDigits ReadWithEstimate(double value)
    {
        var number = RegisterNumber.From(Math.Abs(value));
        var exponent = GetDecimalExponent(number.Exponent + 64);
        var scaled = number.MultiplyByPowerOf10(Count - 1 - exponent);
        while (scaled.Truncate() < MaxDigits / 10)
        {
            scaled = scaled.MultiplyByPowerOf10(1);
            exponent--;
        }

        // A half of the last digit goes away from zero, also from 99...9 to 100...0.
        var digits = (long)scaled.RoundToWholeNumber();
        return digits == MaxDigits
            ? new SignificantDigits(value < 0, MaxDigits / 10, exponent + 1)
            : new SignificantDigits(value < 0, digits, exponent);
    }

    /// <summary>
    /// Keep the first digits and round a half away from zero.
    /// </summary>
    /// <param name="count">The number of digits, from 0 to <see cref="Count"/>.</param>
    internal double Round(int count)
    {
        var unit = PowersOf10[Count - count];
        return XLMath.ToZeroIfSubnormal(ToDouble((_digits + unit / 2) / unit * unit));
    }

    /// <summary>
    /// Keep the first digits and remove the other ones.
    /// </summary>
    /// <param name="count">The number of digits, from 0 to <see cref="Count"/>.</param>
    /// <param name="isExact">Are all removed digits zeros?</param>
    internal double Truncate(int count, out bool isExact)
    {
        // Excel does not remove the zeros at the end of the kept digits.
        var unit = PowersOf10[Count - count];
        isExact = _digits % unit == 0;
        return XLMath.ToZeroIfSubnormal(isExact ? ToDouble() : Scale(_digits / unit, Magnitude - count + 1));
    }

    /// <summary>
    /// Has the other number the same digits and the same exponent? The method ignores the sign.
    /// </summary>
    internal bool HasSameDigits(SignificantDigits other)
    {
        return RemoveLastZero(this) == RemoveLastZero(other);

        // A number with 16 digits can be equal to a number with 15 digits.
        static (long Digits, int Magnitude) RemoveLastZero(SignificantDigits number)
        {
            return number._digits >= MaxDigits && number._digits % 10 == 0
                ? (number._digits / 10, number.Magnitude + 1)
                : (number._digits, number.Magnitude);
        }
    }

    /// <summary>
    /// Get the number with the steps of Excel. The result can be different from the nearest number.
    /// </summary>
    internal double ToDouble() => ToDouble(_digits);

    /// <summary>
    /// Get the number in the same way as <see cref="ToDouble()"/> from the first digits, also if they have zeros at the end.
    /// </summary>
    /// <param name="count">The number of digits, from 1 to <see cref="Count"/>. The other digits must be zeros.</param>
    internal double ToDouble(int count) => Scale(_digits / PowersOf10[Count - count], Magnitude - count + 1);

    /// <summary>
    /// Get the number in the same way as <see cref="ToDouble()"/>, but do not remove the zeros at the end first.
    /// </summary>
    internal double ToDoubleWithZeros() => Scale(_digits, Magnitude - Count + 1);

    /// <summary>
    /// Write all <see cref="Count"/> digits, also zeros at the end.
    /// </summary>
    internal void CopyTo(Span<char> text) => _digits.TryFormat(text, out _, default, CultureInfo.InvariantCulture);

    private double ToDouble(long digits)
    {
        if (digits == 0)
            return 0;

        var exponent = Magnitude - Count + 1;
        for (; digits % 10 == 0; digits /= 10)
            exponent++;

        return Scale(digits, exponent);
    }

    /// <summary>
    /// Get the exact number that the digits show. The number must be 1E14 or more.
    /// </summary>
    internal BigInteger ToWholeNumber() => _digits * BigInteger.Pow(10, Magnitude - Count + 1) * (_isNegative ? -1 : 1);

    /// <summary>
    /// Get the text of the number, as the operator <c>&amp;</c> does. It has an exponent only if the text without the exponent is
    /// longer than 20 characters. The sign is always a hyphen, because .NET has other signs for some cultures, e.g. in Hebrew.
    /// </summary>
    internal string ToText(NumberFormatInfo format)
    {
        const int maxTextLength = 20;
        var sign = _isNegative ? "-" : string.Empty;
        var separator = format.NumberDecimalSeparator;
        Span<char> buffer = stackalloc char[Count];
        CopyTo(buffer);
        var text = buffer.TrimEnd('0');
        var length = Magnitude switch
        {
            < 0 => 1 - Magnitude + text.Length,
            _ when text.Length <= Magnitude + 1 => Magnitude + 1,
            _ => text.Length + 1
        };
        if (length <= maxTextLength)
        {
            return Magnitude switch
            {
                < 0 => $"{sign}0{separator}{new string('0', -Magnitude - 1)}{text}",
                _ when text.Length <= Magnitude + 1 => $"{sign}{text}{new string('0', Magnitude + 1 - text.Length)}",
                _ => $"{sign}{text[..(Magnitude + 1)]}{separator}{text[(Magnitude + 1)..]}"
            };
        }

        // An exponent with three digits leaves less space for the other digits. Excel already does it for the exponent 99.
        const int minLongExponent = 99;
        var exponent = Magnitude;
        if (Math.Abs(exponent) >= minLongExponent)
        {
            var digits = (_digits + 5) / 10 * 10;
            if (digits == MaxDigits)
            {
                digits /= 10;
                exponent++;
            }

            digits.TryFormat(buffer, out _, default, CultureInfo.InvariantCulture);
            text = buffer.TrimEnd('0');
        }

        var fraction = text.Length > 1 ? separator : string.Empty;
        var exponentSign = exponent < 0 ? "-" : "+";
        return $"{sign}{text[0]}{fraction}{text[1..]}E{exponentSign}{Math.Abs(exponent).ToString("00", CultureInfo.InvariantCulture)}";
    }

    /// <summary>
    /// Multiply the digits by a power of 10. The result has no negative zero.
    /// </summary>
    private double Scale(long digits, int exponent)
    {
        if (digits == 0)
            return 0;

        var size = RegisterNumber.From((ulong)digits).MultiplyByPowerOf10(exponent).ToDouble();
        return _isNegative && size != 0 ? -size : size;
    }
}
