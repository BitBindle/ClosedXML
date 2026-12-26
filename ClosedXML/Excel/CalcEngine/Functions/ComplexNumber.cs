using System;
using System.Globalization;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// A complex number of the engineering functions. A cell has it as a text, for example <c>3+4i</c>.
/// </summary>
/// <remarks>
/// A part of a result can be infinite or not a number if it is out of the range of a <see cref="double"/>.
/// </remarks>
internal readonly struct ComplexNumber
{
    /// <summary>
    /// For a larger number, the hyperbolic sine and cosine are half of the exponential function, and the exponential
    /// function is near its limit.
    /// </summary>
    private const double LargeExponent = 700;

    /// <summary>
    /// For a larger number, <c>exp(-2x)</c> is less than the last digit of 1.
    /// </summary>
    private const double AsymptoticLimit = 20;

    /// <param name="real">The real part.</param>
    /// <param name="imaginary">The imaginary part.</param>
    /// <param name="suffix">The letter after the imaginary part, <c>i</c> or <c>j</c>. A real number has none.</param>
    internal ComplexNumber(double real, double imaginary, char? suffix = null)
    {
        // The angle of a number depends on the sign of a zero, but Excel has no negative zero.
        Real = real == 0 ? 0 : real;
        Imaginary = imaginary == 0 ? 0 : imaginary;
        Suffix = suffix;
    }

    internal double Real { get; }

    internal double Imaginary { get; }

    internal char? Suffix { get; }

    internal bool IsZero => Real == 0 && Imaginary == 0;

    /// <summary>
    /// The distance from zero. It is always finite, because a number of a text is below 1E308, and a number of a cell has only one part.
    /// </summary>
    internal double Modulus => double.Hypot(Real, Imaginary);

    /// <summary>
    /// The angle in radians.
    /// </summary>
    internal double Argument => Math.Atan2(Imaginary, Real);

    #region Text

    /// <summary>
    /// Convert a text to a complex number. A space can be before and after a number and a sign.
    /// </summary>
    /// <param name="text">The text.</param>
    /// <param name="culture">The culture with the decimal separator.</param>
    /// <param name="number">The number.</param>
    internal static bool TryParse(ReadOnlySpan<char> text, CultureInfo culture, out ComplexNumber number)
    {
        number = default;
        text = text.Trim(' ');
        if (text.IsEmpty)
            return false;

        var position = 0;
        var hasFirst = TryReadNumber(text, culture, ref position, out var first);
        if (hasFirst && position == text.Length)
        {
            number = new ComplexNumber(first, 0);
            return double.IsFinite(first);
        }

        // The first number is the imaginary part, if only the suffix is after it.
        var (real, imaginary) = (0d, first);
        if (position < text.Length - 1)
        {
            if (!hasFirst || text[position] is not ('+' or '-'))
                return false;

            // The second number can have a sign of its own, e.g. 3+-4i.
            var signPosition = position + 1;
            SkipSpaces(text, ref signPosition);
            var hasOwnSign = text[signPosition] is '+' or '-';
            var isSubtracted = hasOwnSign && text[position] == '-';
            if (hasOwnSign)
                position = signPosition;

            if (!TryReadNumber(text, culture, ref position, out imaginary))
                return false;

            real = first;
            if (isSubtracted)
                imaginary = -imaginary;
        }

        if (position != text.Length - 1 || text[position] is not ('i' or 'j') || !double.IsFinite(real) || !double.IsFinite(imaginary))
            return false;

        number = new ComplexNumber(real, imaginary, text[position]);
        return true;
    }

    /// <summary>
    /// Read a number with an optional sign. Without digits before the suffix, the number is 1 or -1.
    /// </summary>
    private static bool TryReadNumber(ReadOnlySpan<char> text, CultureInfo culture, ref int position, out double number)
    {
        var start = position;
        if (position < text.Length && text[position] is '+' or '-')
            position++;

        var isNegative = position > start && text[start] == '-';
        SkipSpaces(text, ref position);
        var digitsStart = position;
        SkipDigits(text, ref position);
        var digitCount = position - digitsStart;

        var separator = culture.NumberFormat.NumberDecimalSeparator;
        if (text[position..].StartsWith(separator, StringComparison.Ordinal))
        {
            var fraction = position + separator.Length;
            var end = fraction;
            SkipDigits(text, ref end);
            digitCount += end - fraction;
            if (digitCount > 0)
                position = end;
        }

        if (digitCount == 0)
        {
            number = isNegative ? -1 : 1;
            return position == text.Length - 1;
        }

        if (position < text.Length && text[position] is 'E' or 'e')
        {
            var exponent = position + 1;
            if (exponent < text.Length && text[exponent] is '+' or '-')
                exponent++;

            var end = exponent;
            SkipDigits(text, ref end);
            if (end > exponent)
                position = end;
        }

        scoped var digits = text[digitsStart..position];
        if (digits.Length > ScalarValue.MaxNumberDigits)
        {
            const int maxStackLength = 64;
            var limited = digits.Length <= maxStackLength ? stackalloc char[digits.Length] : new char[digits.Length];
            digits.CopyTo(limited);
            ScalarValue.CutDigits(limited);
            digits = limited;
        }

        // The sign is always an ASCII character, but a culture can have a different sign.
        number = separator == "."
            ? double.Parse(digits, NumberStyles.Float, CultureInfo.InvariantCulture)
            : double.Parse(digits.ToString().Replace(separator, "."), NumberStyles.Float, CultureInfo.InvariantCulture);

        // The parts have the same limits as the text of a number. The caller refuses a number that is not finite.
        number = ScalarValue.LimitNumber(number, digits).Match(static x => x, static _ => double.NaN);
        if (isNegative)
            number = -number;

        SkipSpaces(text, ref position);
        return true;
    }

    private static void SkipSpaces(ReadOnlySpan<char> text, ref int position)
    {
        while (position < text.Length && text[position] == ' ')
            position++;
    }

    private static void SkipDigits(ReadOnlySpan<char> text, ref int position)
    {
        while (position < text.Length && char.IsAsciiDigit(text[position]))
            position++;
    }

    /// <summary>
    /// Convert the number to a text. A part that is 0 is not in the text.
    /// </summary>
    /// <returns>The text or <c>null</c>, if a part is out of the range of a number with 15 digits.</returns>
    internal string? ToText(CultureInfo culture)
    {
        CalculationRecorder.Current?.Locale();
        if (!IsInRange(Real) || !IsInRange(Imaginary))
            return null;

        if (Imaginary == 0)
            return ToText(Real, culture);

        var real = Real == 0 ? string.Empty : ToText(Real, culture);
        var sign = Imaginary < 0 ? "-" : Real == 0 ? string.Empty : "+";
        var imaginary = ToText(Math.Abs(Imaginary), culture);
        if (imaginary == "1")
            imaginary = string.Empty;

        return $"{real}{sign}{imaginary}{Suffix ?? 'i'}";
    }

    /// <summary>
    /// Is the number still finite with 15 significant digits?
    /// </summary>
    private static bool IsInRange(double number)
    {
        const double maxNumber = 1.797693134862315e308;
        return Math.Abs(number) < maxNumber;
    }

    /// <summary>
    /// Convert a part to a text with 15 significant digits. The text has an exponent only if it needs more than 21 digits before
    /// the decimal separator or more than 19 after it. The operator <c>&amp;</c> has other limits, e.g. it has an exponent for 1E-19.
    /// </summary>
    private static string ToText(double number, CultureInfo culture)
    {
        const double minNormal = 2.2250738585072014e-308;
        const int maxIntegerDigits = 21;
        const int maxDecimalPlaces = 19;

        // The text is e.g. 1.23456789012345E-020.
        Span<char> text = stackalloc char[24];
        Math.Abs(number).TryFormat(text, out var length, "E14", CultureInfo.InvariantCulture);
        text = text[..length];
        var rounded = double.Parse(text, CultureInfo.InvariantCulture);
        var sign = number < 0 ? "-" : string.Empty;

        // Excel does not write a number below this one, but it writes the sign.
        if (rounded < minNormal)
            return sign + "0";

        var exponentIndex = text.IndexOf('E');
        var exponent = int.Parse(text[(exponentIndex + 1)..], NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture);
        var digitCount = text[..exponentIndex].TrimEnd('0').Length - 1;
        var hasExponent = exponent >= maxIntegerDigits || digitCount - 1 - exponent > maxDecimalPlaces;
        var digits = hasExponent
            ? rounded.ToString("0.##############E+00", CultureInfo.InvariantCulture)
            : decimal.Parse(text, NumberStyles.Float, CultureInfo.InvariantCulture).ToString("0.###################", CultureInfo.InvariantCulture);

        // Only the decimal separator depends on the culture. The sign of an exponent is always an ASCII character.
        return sign + digits.Replace(".", culture.NumberFormat.NumberDecimalSeparator);
    }

    #endregion

    #region Arithmetic

    internal ComplexNumber Conjugate() => With(Real, -Imaginary);

    internal ComplexNumber Add(ComplexNumber other, char? suffix)
    {
        return new ComplexNumber(Real + other.Real, Imaginary + other.Imaginary, suffix);
    }

    internal ComplexNumber Subtract(ComplexNumber other, char? suffix)
    {
        return new ComplexNumber(Real - other.Real, Imaginary - other.Imaginary, suffix);
    }

    internal ComplexNumber Multiply(ComplexNumber other, char? suffix)
    {
        return new ComplexNumber(
            Real * other.Real - Imaginary * other.Imaginary,
            Real * other.Imaginary + Imaginary * other.Real,
            suffix);
    }

    /// <summary>
    /// Divide by a number that is not zero.
    /// </summary>
    internal ComplexNumber Divide(ComplexNumber divisor, char? suffix)
    {
        if (IsZero)
            return new ComplexNumber(0, 0, suffix);

        // The squares of the parts can be out of the range, although the quotient is not. A scale by a power of 2 is exact.
        var (a, b, exponent) = Scale();
        var (c, d, divisorExponent) = divisor.Scale();
        var square = c * c + d * d;
        return new ComplexNumber(
            Math.ScaleB((a * c + b * d) / square, exponent - divisorExponent),
            Math.ScaleB((b * c - a * d) / square, exponent - divisorExponent),
            suffix);
    }

    private ComplexNumber Reciprocal() => new ComplexNumber(1, 0).Divide(this, Suffix);

    /// <summary>
    /// Get the parts with a scale, so that the larger part is between 1 and 2.
    /// </summary>
    private (double Real, double Imaginary, int Exponent) Scale()
    {
        var exponent = Math.ILogB(Math.Max(Math.Abs(Real), Math.Abs(Imaginary)));
        return (Math.ScaleB(Real, -exponent), Math.ScaleB(Imaginary, -exponent), exponent);
    }

    internal ComplexNumber Sqrt()
    {
        if (IsZero)
            return this;

        // The sum has no difference of similar numbers. An even exponent has an exact square root.
        var (real, imaginary, exponent) = Scale();
        if (exponent % 2 != 0)
        {
            (real, imaginary) = (real * 2, imaginary * 2);
            exponent--;
        }

        var larger = Math.Sqrt((Math.Abs(real) + double.Hypot(real, imaginary)) / 2);
        var smaller = Math.Abs(imaginary) / (2 * larger);
        var (rootReal, rootImaginary) = real >= 0 ? (larger, smaller) : (smaller, larger);
        return With(
            Math.ScaleB(rootReal, exponent / 2),
            Math.ScaleB(imaginary < 0 ? -rootImaginary : rootImaginary, exponent / 2));
    }

    /// <summary>
    /// Raise a number that is not zero to a power.
    /// </summary>
    internal ComplexNumber Power(double power)
    {
        // The formula of Excel, with its rounding errors.
        var powerModulus = Math.Pow(Modulus, power);
        var (sin, cos) = Math.SinCos(power * Argument);
        return With(powerModulus * cos, powerModulus * sin);
    }

    internal ComplexNumber Exp()
    {
        var (sin, cos) = Math.SinCos(Imaginary);
        return With(MultiplyExp(cos, Real), MultiplyExp(sin, Real));
    }

    /// <summary>
    /// The natural logarithm of a number that is not zero, divided by the logarithm of the base.
    /// </summary>
    internal ComplexNumber Log(double logarithmOfBase)
    {
        return With(Math.Log(Modulus) / logarithmOfBase, Argument / logarithmOfBase);
    }

    #endregion

    #region Trigonometry

    internal ComplexNumber Sin()
    {
        var (sin, cos) = Math.SinCos(Real);
        return With(MultiplyCosh(sin, Imaginary), MultiplySinh(cos, Imaginary));
    }

    internal ComplexNumber Cos()
    {
        var (sin, cos) = Math.SinCos(Real);
        return With(MultiplyCosh(cos, Imaginary), -MultiplySinh(sin, Imaginary));
    }

    internal ComplexNumber Tan()
    {
        // The formula with the squares does not subtract similar numbers, unlike the quotient of the sine and the cosine.
        var (sin, cos) = Math.SinCos(Real);
        if (Math.Abs(Imaginary) > AsymptoticLimit)
            return With(4 * sin * cos * Math.Exp(-2 * Math.Abs(Imaginary)), Math.Sign(Imaginary));

        var (sinh, cosh) = (Math.Sinh(Imaginary), Math.Cosh(Imaginary));
        var square = cos * cos + sinh * sinh;
        return With(sin * cos / square, sinh * cosh / square);
    }

    internal ComplexNumber Cot()
    {
        var (sin, cos) = Math.SinCos(Real);
        if (Math.Abs(Imaginary) > AsymptoticLimit)
            return With(4 * sin * cos * Math.Exp(-2 * Math.Abs(Imaginary)), -Math.Sign(Imaginary));

        // The squares of very small numbers lose digits. The cotangent of such a number is its reciprocal.
        if (Math.Abs(Real) < 1e-100 && Math.Abs(Imaginary) < 1e-100)
            return Reciprocal();

        var (sinh, cosh) = (Math.Sinh(Imaginary), Math.Cosh(Imaginary));
        var square = sin * sin + sinh * sinh;
        return With(sin * cos / square, -sinh * cosh / square);
    }

    internal ComplexNumber Csc()
    {
        if (Math.Abs(Imaginary) <= AsymptoticLimit)
            return Sin().Reciprocal();

        var (sin, cos) = Math.SinCos(Real);
        var factor = 2 * Math.Exp(-Math.Abs(Imaginary));
        return With(factor * sin, -Math.Sign(Imaginary) * factor * cos);
    }

    internal ComplexNumber Sec()
    {
        if (Math.Abs(Imaginary) <= AsymptoticLimit)
            return Cos().Reciprocal();

        var (sin, cos) = Math.SinCos(Real);
        var factor = 2 * Math.Exp(-Math.Abs(Imaginary));
        return With(factor * cos, Math.Sign(Imaginary) * factor * sin);
    }

    // sinh(z) = -i*sin(iz)
    internal ComplexNumber Sinh() => MultiplyI().Sin().DivideI();

    internal ComplexNumber Cosh() => MultiplyI().Cos();

    // csch(z) = i*csc(iz)
    internal ComplexNumber Csch() => MultiplyI().Csc().MultiplyI();

    internal ComplexNumber Sech() => MultiplyI().Sec();

    private ComplexNumber MultiplyI() => With(-Imaginary, Real);

    private ComplexNumber DivideI() => With(Imaginary, -Real);

    private static double MultiplyCosh(double factor, double x)
    {
        return Math.Abs(x) > LargeExponent ? MultiplyExp(factor / 2, Math.Abs(x)) : factor * Math.Cosh(x);
    }

    private static double MultiplySinh(double factor, double x)
    {
        return Math.Abs(x) > LargeExponent ? MultiplyExp(Math.Sign(x) * factor / 2, Math.Abs(x)) : factor * Math.Sinh(x);
    }

    /// <summary>
    /// Multiply by the exponential function. The function can be out of the range, although the product is not.
    /// </summary>
    private static double MultiplyExp(double factor, double x)
    {
        if (Math.Abs(x) <= LargeExponent)
            return factor * Math.Exp(x);

        var root = Math.Exp(x / 2);
        return factor * root * root;
    }

    #endregion

    private ComplexNumber With(double real, double imaginary) => new(real, imaginary, Suffix);
}
