using System;
using System.Globalization;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// The first 15 significant digits of a number that is not zero. Excel uses these digits and not the binary fraction for
/// rounding, so <c>ROUND(1.005,2)</c> is <c>1.01</c>.
/// </summary>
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

    /// <summary>
    /// Read the digits of a finite number that is not zero. A half of the last digit goes away from zero.
    /// </summary>
    internal static SignificantDigits Read(double value)
    {
        // The text is e.g. 1.23456789012345678900E+005. The formats with 15 digits round a half to the even digit.
        Span<char> text = stackalloc char[32];
        Math.Abs(value).TryFormat(text, out var length, "E20", CultureInfo.InvariantCulture);
        long digits = text[0] - '0';
        foreach (var digit in text.Slice(2, Count - 1))
            digits = digits * 10 + digit - '0';

        if (text[Count + 1] >= '5')
            digits++;

        var exponent = text[..length].IndexOf('E') + 1;
        var magnitude = int.Parse(text[exponent..length], NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture);
        return digits == MaxDigits
            ? new SignificantDigits(value < 0, MaxDigits / 10, magnitude + 1)
            : new SignificantDigits(value < 0, digits, magnitude);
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
        var rest = _digits % PowersOf10[Count - count];
        isExact = rest == 0;
        return XLMath.ToZeroIfSubnormal(ToDouble(_digits - rest));
    }

    internal double ToDouble() => ToDouble(_digits);

    /// <summary>
    /// Write all <see cref="Count"/> digits, also zeros at the end.
    /// </summary>
    internal void CopyTo(Span<char> text) => _digits.TryFormat(text, out _, default, CultureInfo.InvariantCulture);

    private double ToDouble(long digits)
    {
        var exponent = Magnitude - Count + 1;

        // Both numbers are exact, so the operation has only one rounding.
        double size;
        if (exponent is <= 0 and > -Count)
        {
            size = (double)digits / PowersOf10[-exponent];
        }
        else
        {
            Span<char> text = stackalloc char[32];
            text.TryWrite(CultureInfo.InvariantCulture, $"{digits}E{exponent}", out var length);
            size = double.Parse(text[..length], NumberStyles.Float, CultureInfo.InvariantCulture);
        }

        // The result has no negative zero.
        return _isNegative && size != 0 ? -size : size;
    }
}
