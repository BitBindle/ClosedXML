using System;
using System.Globalization;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// A complex number of the engineering functions. A cell has it as a text, for example <c>3+4i</c>.
/// </summary>
/// <remarks>
/// <para>
/// The functions use the steps of Excel, also if other steps have a smaller rounding error. The texts have 15 digits, so a
/// rounding error of a step is often visible. The steps are from the recorded results of Excel in DnaCalc.
/// </para>
/// <para>
/// A part of a result can be infinite or not a number if it is out of the range of a <see cref="double"/>. Then the result
/// is an error.
/// </para>
/// </remarks>
internal readonly struct ComplexNumber
{
    /// <summary>
    /// The largest real part for which Excel calculates the exponential function.
    /// </summary>
    private const double MaxExponent = 709.7;

    /// <summary>
    /// The largest angle for which Excel calculates the sine and the cosine of <c>IMEXP</c>, <c>IMPOWER</c>, <c>IMSIN</c> and
    /// <c>IMCOS</c>.
    /// </summary>
    private const double MaxAngle = MathTrig.MaxAngle - 1;

    /// <summary>
    /// The factor for the logarithm with the base 10.
    /// </summary>
    internal const double Log10OfE = 0.43429448190325182;

    /// <summary>
    /// The factor for the logarithm with the base 2. The factor of Excel is the next larger <see cref="double"/>.
    /// </summary>
    internal const double Log2OfE = 1.4426950408889636;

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
    internal double Modulus
    {
        get
        {
            var (real, imaginary) = (Math.Abs(Real), Math.Abs(Imaginary));
            if (real == 0 || imaginary == 0)
                return real + imaginary;

            var larger = Math.Max(real, imaginary);
            var ratio = RegisterMath.Divide(Math.Min(real, imaginary), larger);
            return RegisterMath.Multiply(larger, RegisterMath.Sqrt(RegisterMath.Add(1, RegisterMath.Multiply(ratio, ratio))));
        }
    }

    /// <summary>
    /// The angle in radians. It is <c>null</c> for zero, and also if the quotient of the parts is too large.
    /// </summary>
    internal double? Argument
    {
        get
        {
            // Excel divides by the real part, so a number with less than the 53 bits of a double is zero.
            if (XLMath.ToZeroIfSubnormal(Real) == 0)
                return Imaginary == 0 ? null : Math.CopySign(Math.PI / 2, Imaginary);

            var ratio = RegisterMath.Divide(Imaginary, Real);
            if (!double.IsFinite(ratio))
                return null;

            var angle = ElementaryMath.Atan(ratio);
            return XLMath.ToZeroIfSubnormal(Real < 0 ? RegisterMath.Add(angle, Math.CopySign(Math.PI, Imaginary)) : angle);
        }
    }

    #region Text

    /// <summary>
    /// Convert a text to a complex number. A space can be before and after a number.
    /// </summary>
    /// <param name="text">The text.</param>
    /// <param name="ctx">The context with the culture, the clock and the date system.</param>
    /// <param name="number">The number.</param>
    internal static bool TryParse(ReadOnlySpan<char> text, CalcContext ctx, out ComplexNumber number)
    {
        number = default;
        text = text.Trim(' ');
        if (text.IsEmpty)
            return false;

        char? suffix = text[^1] is 'i' or 'j' ? text[^1] : null;
        if (suffix is not null)
            text = text[..^1];

        if (!TryGetFirstLength(text, out var firstLength))
            return false;

        var first = text[..firstLength];
        var second = text[firstLength..];
        var (real, imaginary) = (0d, 0d);
        if (suffix is null)
        {
            if (!second.IsEmpty || !TryReadPart(first, ctx, out real))
                return false;
        }
        else if (second.IsEmpty)
        {
            if (!TryReadImaginary(first, ctx, out imaginary))
                return false;
        }
        else if (!TryReadPart(first, ctx, out real) || !TryReadImaginary(second, ctx, out imaginary))
        {
            return false;
        }

        number = new ComplexNumber(real, imaginary, suffix);
        return true;
    }

    /// <summary>
    /// Find the sign between the two parts. All characters after this sign are in the second part, also a hyphen of a date.
    /// </summary>
    /// <returns><c>false</c> if the letter <c>e</c> is not the start of an exponent.</returns>
    private static bool TryGetFirstLength(ReadOnlySpan<char> text, out int length)
    {
        // The first character can be the sign of the first part.
        for (length = text is ['+' or '-', ..] ? 1 : 0; length < text.Length && text[length] is not ('+' or '-'); ++length)
        {
            if (text[length] is not ('e' or 'E'))
                continue;

            if (length + 1 == text.Length || !(char.IsAsciiDigit(text[length + 1]) || text[length + 1] is '+' or '-'))
                return false;

            length++;
        }

        return true;
    }

    /// <summary>
    /// Read the imaginary part. Without a number, it is 1 or -1.
    /// </summary>
    private static bool TryReadImaginary(ReadOnlySpan<char> text, CalcContext ctx, out double number)
    {
        number = text is "-" ? -1 : 1;
        return text is "" or "+" or "-" || TryReadPart(text, ctx, out number);
    }

    /// <summary>
    /// Read a part with an optional sign. The number after this sign can have a sign of its own, e.g. <c>3+-4i</c>.
    /// </summary>
    private static bool TryReadPart(ReadOnlySpan<char> text, CalcContext ctx, out double number)
    {
        var isNegative = text[0] == '-';
        if (text[0] is '+' or '-')
            text = text[1..];

        // Excel converts other texts, e.g. "12%" or "1 1/2", as it converts an argument of a function. An argument can have a tab or a
        // line break around a date, but a complex number can't.
        if (!TryReadDecimalNumber(text, ctx.Culture, out number) &&
            (text.IndexOfAny("\t\n\v\f\r") >= 0 || !ScalarValue.TextToNumber(text.ToString(), ctx.Culture, ctx.TimeProvider, ctx.Use1904DateSystem, isArgument: true).TryPickT0(out number, out _)))
            return false;

        // The result of a subtraction is never a negative zero.
        if (isNegative)
            number = 0 - number;

        return double.IsFinite(number);
    }

    /// <summary>
    /// Read a number that has only digits, a decimal separator, an exponent and a sign.
    /// </summary>
    private static bool TryReadDecimalNumber(ReadOnlySpan<char> text, CultureInfo culture, out double number)
    {
        number = 0;
        text = text.Trim(' ');
        var isNegative = text.StartsWith("-");
        if (isNegative || text.StartsWith("+"))
            text = text[1..].TrimStart(' ');

        var position = 0;
        SkipDigits(text, ref position);
        var digitCount = position;
        var separator = culture.NumberFormat.NumberDecimalSeparator;
        if (text[position..].StartsWith(separator, StringComparison.Ordinal))
        {
            var fraction = position + separator.Length;
            position = fraction;
            SkipDigits(text, ref position);
            digitCount += position - fraction;
        }

        if (digitCount == 0)
            return false;

        if (position < text.Length && text[position] is 'E' or 'e')
        {
            position++;
            if (position < text.Length && text[position] is '+' or '-')
                position++;

            var exponent = position;
            SkipDigits(text, ref position);
            if (position == exponent)
                return false;
        }

        if (position < text.Length)
            return false;

        scoped var digits = text;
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

        // The parts have the same limits and the same steps as the text of a number. The caller refuses a number that is not
        // finite.
        number = ScalarValue.LimitNumber(number, digits).Match(static x => x, static _ => double.NaN);
        number = ScalarValue.ConvertDigits(digits, number);
        if (isNegative)
            number = 0 - number;

        return true;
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
        if (!IsInRange(Real) || !IsInRange(Imaginary))
            return null;

        CalculationRecorder.Current?.Locale();
        if (Imaginary == 0)
            return ToText(Real, culture);

        var real = Real == 0 ? string.Empty : ToText(Real, culture);
        var sign = Imaginary < 0 ? "-" : Real == 0 ? string.Empty : "+";

        // A number that is 1 only with 15 digits stays in the text.
        var size = Math.Abs(Imaginary);
        var imaginary = size == 1 ? string.Empty : ToText(size, culture);

        return $"{real}{sign}{imaginary}{Suffix ?? 'i'}";
    }

    /// <summary>
    /// The largest number is the result of a step that is too large. Excel writes the next smaller number.
    /// </summary>
    private static bool IsInRange(double number) => Math.Abs(number) < double.MaxValue;

    /// <summary>
    /// Convert a part to a text with 15 significant digits. The text has an exponent only if it needs more than 21 digits before
    /// the decimal separator or more than 19 after it. The operator <c>&amp;</c> has other limits, e.g. it has an exponent for 1E-19.
    /// </summary>
    private static string ToText(double number, CultureInfo culture)
    {
        const double minNormal = 2.2250738585072014e-308;
        const int maxIntegerDigits = 21;
        const int maxDecimalPlaces = 19;

        if (number == 0)
            return "0";

        // Excel does not write a number below the smallest one, but it writes the sign.
        var sign = number < 0 ? "-" : string.Empty;
        if (Math.Abs(number) < minNormal)
            return sign + "0";

        var digits = SignificantDigits.ReadDirected(number, out _);
        if (Math.Abs(digits.ToDouble()) < minNormal)
            return sign + "0";

        // The rounded number can be too large for a double, so the text uses only the digits.
        var exponent = digits.Magnitude;
        Span<char> text = stackalloc char[SignificantDigits.Count];
        digits.CopyTo(text);
        var significant = text.TrimEnd('0');
        var separator = culture.NumberFormat.NumberDecimalSeparator;
        if (exponent < maxIntegerDigits && significant.Length - 1 - exponent <= maxDecimalPlaces)
        {
            // Only the decimal separator depends on the culture. The sign of an exponent is always an ASCII character.
            return exponent switch
            {
                < 0 => $"{sign}0{separator}{new string('0', -exponent - 1)}{significant}",
                _ when significant.Length > exponent + 1 => $"{sign}{text[..(exponent + 1)]}{separator}{significant[(exponent + 1)..]}",
                < SignificantDigits.Count => $"{sign}{text[..(exponent + 1)]}",
                _ => $"{sign}{text}{new string('0', exponent + 1 - text.Length)}"
            };
        }

        var fraction = significant.Length > 1 ? separator : string.Empty;
        return $"{sign}{significant[0]}{fraction}{significant[1..]}E{(exponent < 0 ? '-' : '+')}{Math.Abs(exponent).ToString("00", CultureInfo.InvariantCulture)}";
    }

    #endregion

    #region Arithmetic

    internal ComplexNumber Conjugate() => With(Real, -Imaginary);

    internal ComplexNumber Add(ComplexNumber other, char? suffix)
    {
        return new ComplexNumber(RegisterMath.Add(Real, other.Real), RegisterMath.Add(Imaginary, other.Imaginary), suffix);
    }

    /// <summary>
    /// Subtract a complex number. Excel replaces a part of the result that is too large with 0.
    /// </summary>
    internal ComplexNumber Subtract(ComplexNumber other, char? suffix)
    {
        return new ComplexNumber(Difference(Real, other.Real), Difference(Imaginary, other.Imaginary), suffix);

        static double Difference(double x, double y)
        {
            var difference = RegisterMath.Subtract(x, y);
            return double.IsFinite(difference) ? difference : 0;
        }
    }

    /// <summary>
    /// Are both parts numbers? A result that is too large has a part that is infinite or not a number.
    /// </summary>
    internal bool IsFinite => double.IsFinite(Real) && double.IsFinite(Imaginary);

    internal ComplexNumber Multiply(ComplexNumber other, char? suffix)
    {
        return new ComplexNumber(
            RegisterMath.Subtract(Product(Real, other.Real), Product(Imaginary, other.Imaginary)),
            RegisterMath.Add(Product(Real, other.Imaginary), Product(Imaginary, other.Real)),
            suffix);
    }

    /// <summary>
    /// Divide by a complex number. The result is <c>null</c> for a divisor that is zero or too large.
    /// </summary>
    internal ComplexNumber? Divide(ComplexNumber divisor, char? suffix)
    {
        if (XLMath.ToZeroIfSubnormal(divisor.Real) == 0 && XLMath.ToZeroIfSubnormal(divisor.Imaginary) == 0)
            return null;

        // The squares of the parts can be out of the range, although the quotient is not. So Excel uses the quotient of the
        // parts of the divisor.
        double real, imaginary, denominator;
        if (Math.Abs(divisor.Real) >= Math.Abs(divisor.Imaginary))
        {
            var ratio = Quotient(divisor.Imaginary, divisor.Real);
            denominator = RegisterMath.Add(divisor.Real, Product(divisor.Imaginary, ratio));
            real = RegisterMath.Add(Real, Product(Imaginary, ratio));
            imaginary = RegisterMath.Subtract(Imaginary, Product(Real, ratio));
        }
        else
        {
            var ratio = Quotient(divisor.Real, divisor.Imaginary);
            denominator = RegisterMath.Add(divisor.Imaginary, Product(divisor.Real, ratio));
            real = RegisterMath.Add(Product(Real, ratio), Imaginary);
            imaginary = RegisterMath.Subtract(Product(Imaginary, ratio), Real);
        }

        return double.IsFinite(denominator)
            ? new ComplexNumber(Quotient(real, denominator), Quotient(imaginary, denominator), suffix)
            : null;
    }

    /// <summary>
    /// The square root. The angle of the result has a rounding error, so e.g. the real part of the root of -1 is not zero.
    /// </summary>
    internal ComplexNumber Sqrt()
    {
        // Excel uses the angle zero if there is no angle.
        var (realSquare, imaginarySquare) = (Product(Real, Real), Product(Imaginary, Imaginary));
        var sum = RegisterMath.Add(realSquare, imaginarySquare);
        if (double.IsInfinity(sum) && double.IsFinite(realSquare) && double.IsFinite(imaginarySquare))
            return With(0, 0);

        var modulus = RegisterMath.Sqrt(RegisterMath.Sqrt(sum));
        var (sin, cos) = CircularMath.SinCos(Quotient(Argument ?? 0, 2));
        return With(Product(modulus, cos), Product(modulus, sin));
    }

    /// <summary>
    /// Raise the number to a power. The result is <c>null</c> if it does not exist.
    /// </summary>
    internal ComplexNumber? Power(double power)
    {
        if (IsZero)
            return power > 0 ? this : null;

        if ((Imaginary == 0 && Real > 0 ? 0 : Argument) is not { } argument)
            return null;

        // Only a positive real number and a number without a real part have no square.
        var modulus = Imaginary == 0 && Real < 0 ? RegisterMath.Sqrt(Product(Real, Real)) : ModulusOfSquares;
        if (!double.IsFinite(modulus))
            return null;

        // Excel looks at the angle before it looks at the distance from zero.
        var angle = RegisterMath.Multiply(argument, power);
        if (double.IsInfinity(angle))
            return power < 0 ? With(0, 0) : null;

        if (modulus == 0)
            return power > 0 ? With(0, 0) : null;

        if (!XLMath.Pow(modulus, power).TryPickT0(out var powerModulus, out _))
            return null;

        var (sin, cos) = SinCosOfLimitedAngle(angle);
        return With(Product(powerModulus, cos), Product(powerModulus, sin));
    }

    internal ComplexNumber Exp()
    {
        // The largest number is the exponential of a real part that is too large.
        var exponential = Real > MaxExponent ? double.MaxValue : XLMath.ToZeroIfSubnormal(Math.Exp(Real));
        var (sin, cos) = SinCosOfLimitedAngle(Imaginary);
        return With(Product(exponential, cos), Product(exponential, sin));
    }

    /// <summary>
    /// The logarithm of the number.
    /// </summary>
    /// <param name="factor">The reciprocal of the natural logarithm of the base.</param>
    /// <returns>The logarithm or <c>null</c>, if the square of the distance from zero is zero or too large.</returns>
    internal ComplexNumber? Log(double factor)
    {
        // A number without an imaginary part has the angle zero or pi, also if it is too small for a division.
        var modulus = ModulusOfSquares;
        var argument = Imaginary != 0 ? Argument : Real < 0 ? Math.PI : 0;
        if (modulus == 0 || !double.IsFinite(modulus) || argument is not { } angle)
            return null;

        return With(Product(ElementaryMath.Log(modulus), factor), Product(angle, factor));
    }

    /// <summary>
    /// The distance from zero as the square root of the sum of the squares. A square can be too small or too large, although
    /// the <see cref="Modulus"/> is not. A number with only one part has no square here.
    /// </summary>
    private double ModulusOfSquares => Real == 0 || Imaginary == 0
        ? Math.Abs(Real + Imaginary)
        : RegisterMath.Sqrt(RegisterMath.Add(Product(Real, Real), Product(Imaginary, Imaginary)));

    /// <summary>
    /// The sine and the cosine of an angle. For a larger angle than <see cref="MaxAngle"/>, both are the largest number.
    /// </summary>
    private static (double Sin, double Cos) SinCosOfLimitedAngle(double angle)
    {
        return Math.Abs(angle) > MaxAngle ? (double.MaxValue, double.MaxValue) : CircularMath.SinCos(angle);
    }

    #endregion

    #region Trigonometry

    // An angle that is too large has no sine and no cosine. Then the parts of the result are not numbers, so the result is an
    // error. A result is null if it does not exist for a different reason.

    internal ComplexNumber? Sin()
    {
        if (Math.Abs(Real) > MaxAngle || !TryGetHyperbolicOfExp(Imaginary, out var sinh, out var cosh))
            return null;

        var (sin, cos) = SinCos(Real);
        return With(Product(sin, cosh), Product(cos, sinh));
    }

    internal ComplexNumber? Cos()
    {
        if (Math.Abs(Real) > MaxAngle || !TryGetHyperbolicOfExp(Imaginary, out var sinh, out var cosh))
            return null;

        var (sin, cos) = SinCos(Real);
        return With(Product(cos, cosh), -Product(sin, sinh));
    }

    internal ComplexNumber? Tan()
    {
        // Excel looks at the imaginary part before it looks at the angle.
        if (HasLargeSquare(Imaginary))
            return With(0, Math.Sign(Imaginary));

        return Imaginary == 0 ? With(Tan(Real), 0) : TanOfDoubleAngle(isCotangent: false);
    }

    internal ComplexNumber? Cot()
    {
        if (HasLargeSquare(Imaginary))
            return With(0, -Math.Sign(Imaginary));

        if (Imaginary != 0)
            return TanOfDoubleAngle(isCotangent: true);

        // Excel has no error for a real number that is too large.
        var tan = Tan(Real);
        return double.IsNaN(tan) ? With(0, 0) : ReciprocalOfReal(tan);
    }

    /// <summary>
    /// The tangent is <c>(sin(2x) + i*sinh(2y)) / (cosh(2y) + cos(2x))</c>, and the cotangent is
    /// <c>(sin(2x) - i*sinh(2y)) / (cosh(2y) - cos(2x))</c>. The denominator loses digits if it is small.
    /// </summary>
    private ComplexNumber? TanOfDoubleAngle(bool isCotangent)
    {
        var (sin, cos) = SinCos(Real);
        var (sinh, cosh) = GetHyperbolicOfNegative(2 * Imaginary);
        var part = isCotangent ? cos : sin;
        var denominator = RegisterMath.Subtract(RegisterMath.Add(cosh, 1), Product(2 * part, part));
        if (denominator == 0)
            return null;

        return With(Quotient(RegisterMath.Multiply(2 * sin, cos), denominator), Quotient(isCotangent ? -sinh : sinh, denominator));
    }

    internal ComplexNumber? Csc() => ReciprocalOfCircular(isCosecant: true);

    internal ComplexNumber? Sec() => ReciprocalOfCircular(isCosecant: false);

    /// <summary>
    /// The cosecant is <c>(sin(x)*cosh(y) - i*cos(x)*sinh(y)) / (sinh(y)^2 + sin(x)^2)</c>, and the secant is
    /// <c>(cos(x)*cosh(y) + i*sin(x)*sinh(y)) / (sinh(y)^2 + cos(x)^2)</c>.
    /// </summary>
    private ComplexNumber? ReciprocalOfCircular(bool isCosecant)
    {
        if (HasLargeExp(Imaginary))
            return With(0, 0);

        var (sin, cos) = SinCos(Real);
        var (first, second) = isCosecant ? (sin, -cos) : (cos, sin);
        if (Imaginary == 0)
            return ReciprocalOfReal(first);

        if (HasLargeSquare(Imaginary))
        {
            // Both hyperbolic functions are half of the exponential function.
            var half = Math.Exp(Math.Abs(Imaginary)) / 2;
            return With(Quotient(first, half), Quotient(Math.Sign(Imaginary) * second, half));
        }

        // The square of the hyperbolic sine is from the double angle.
        var (sinh, cosh) = GetHyperbolicOfNegative(Imaginary);
        var square = RegisterMath.Subtract(GetHyperbolicOfNegative(2 * Imaginary).Cosh, 1) / 2;
        var denominator = RegisterMath.Add(square, RegisterMath.Multiply(first, first));
        if (denominator == 0)
            return null;

        return With(Product(first, RegisterMath.Divide(cosh, denominator)), Product(second, RegisterMath.Divide(sinh, denominator)));
    }

    internal ComplexNumber Sinh()
    {
        if (Imaginary != 0 && HasLargeExp(Real))
        {
            var (first, second) = GetLargeHyperbolicParts();
            return With(Math.Sign(Real) * first, second);
        }

        var (sinh, cosh) = GetHyperbolic(Real);
        if (Imaginary == 0)
            return With(XLMath.ToZeroIfSubnormal(sinh), 0);

        var (sin, cos) = SinCos(Imaginary);
        return With(Product(sinh, cos), Product(cosh, sin));
    }

    internal ComplexNumber Cosh()
    {
        if (Imaginary != 0 && HasLargeExp(Real))
        {
            var (first, second) = GetLargeHyperbolicParts();
            return With(first, Math.Sign(Real) * second);
        }

        var (sinh, cosh) = GetHyperbolic(Real);
        if (Imaginary == 0)
            return With(cosh, 0);

        var (sin, cos) = SinCos(Imaginary);
        return With(Product(cosh, cos), Product(sinh, sin));
    }

    /// <summary>
    /// The products of a circular function of the imaginary part and half of the exponential function of the real part. Excel
    /// adds the logarithm to the exponent, so a negative sine or cosine has no result.
    /// </summary>
    private (double Cos, double Sin) GetLargeHyperbolicParts()
    {
        var exponent = Math.Abs(Real);
        var (sin, cos) = SinCos(Imaginary);
        return (MultiplyExp(cos), MultiplyExp(sin));

        double MultiplyExp(double factor)
        {
            var half = Quotient(factor, 2);
            return half > 0 ? Math.Exp(exponent + ElementaryMath.Log(half)) : double.NaN;
        }
    }

    internal ComplexNumber? Csch() => ReciprocalOfHyperbolic(isCosecant: true);

    internal ComplexNumber? Sech() => ReciprocalOfHyperbolic(isCosecant: false);

    /// <summary>
    /// The hyperbolic cosecant is <c>(sinh(x)*cos(y) - i*cosh(x)*sin(y)) / (sinh(x)^2 + sin(y)^2)</c>, and the hyperbolic
    /// secant is <c>(cosh(x)*cos(y) - i*sinh(x)*sin(y)) / (sinh(x)^2 + cos(y)^2)</c>.
    /// </summary>
    private ComplexNumber? ReciprocalOfHyperbolic(bool isCosecant)
    {
        if (Imaginary != 0 && HasLargeExp(Real))
            return With(0, 0);

        var (sinh, cosh) = GetHyperbolic(Real);
        if (Imaginary == 0)
        {
            // Excel accepts a divisor here that has less than the 53 bits of a double. The circular functions do not.
            var divisor = isCosecant ? sinh : cosh;
            return divisor == 0 ? null : With(Quotient(1, divisor), 0);
        }

        var (sin, cos) = SinCos(Imaginary);
        if (HasLargeSquare(Real))
        {
            // Both hyperbolic functions have the same size. Excel has the wrong signs for the cosecant.
            var sign = Math.Sign(Real);
            return isCosecant
                ? With(Quotient(-sign * cos, cosh), Quotient(sin, cosh))
                : With(Quotient(cos, cosh), Quotient(-sign * sin, cosh));
        }

        // The squares are of the double numbers. A smaller number has a square that is zero.
        var (first, second, part) = isCosecant ? (sinh, cosh, sin) : (cosh, sinh, cos);
        var denominator = RegisterMath.Add(Product(2 * sinh, 2 * sinh), Product(2 * part, 2 * part));
        if (denominator == 0)
            return null;

        return With(Quotient(4 * RegisterMath.Multiply(first, cos), denominator), Quotient(-4 * RegisterMath.Multiply(second, sin), denominator));
    }

    /// <returns>The reciprocal or <c>null</c>, if the number has less than the 53 bits of a double.</returns>
    private ComplexNumber? ReciprocalOfReal(double number)
    {
        return XLMath.ToZeroIfSubnormal(number) == 0 ? null : With(Quotient(1, number), 0);
    }

    /// <summary>
    /// Is the exponential function too large for a double, or nearly too large? The limits of Excel are not symmetrical.
    /// </summary>
    private static bool HasLargeExp(double x) => x is > 709 or < -708;

    /// <summary>
    /// Is the square of the exponential function too large for a double, or nearly too large?
    /// </summary>
    private static bool HasLargeSquare(double x) => x is > 354.5 or < -354;

    private static (double Sin, double Cos) SinCos(double angle)
    {
        return Math.Abs(angle) < MathTrig.MaxAngle ? CircularMath.SinCos(angle) : (double.NaN, double.NaN);
    }

    private static double Tan(double angle) => Math.Abs(angle) < MathTrig.MaxAngle ? CircularMath.Tan(angle) : double.NaN;

    /// <summary>
    /// The hyperbolic functions for <c>IMSIN</c> and <c>IMCOS</c>. A small number has no series, so it loses digits.
    /// </summary>
    private static bool TryGetHyperbolicOfExp(double x, out double sinh, out double cosh)
    {
        var exponential = Math.Exp(x);
        var reciprocal = RegisterMath.Divide(1, exponential);
        sinh = (exponential - reciprocal) / 2;
        cosh = (exponential + reciprocal) / 2;
        return x <= MaxExponent && double.IsNormal(exponential);
    }

    /// <summary>
    /// The hyperbolic functions for the functions of complex numbers in Excel 2013. A small number has a series.
    /// </summary>
    private static (double Sinh, double Cosh) GetHyperbolic(double x)
    {
        const double minLarge = 20;
        const double maxSinhSeries = 0.01;
        const double maxCoshSeries = 0.0001;

        var size = Math.Abs(x);
        if (size >= minLarge)
        {
            var half = Math.Exp(size) / 2;
            return (Math.Sign(x) * half, half);
        }

        // The exponent has the opposite sign.
        var exponential = Math.Exp(-x);
        var reciprocal = RegisterMath.Divide(1, exponential);
        return (
            size <= maxSinhSeries
                ? RegisterMath.Add(RegisterMath.Add(x, x * x * x / 6), x * x * x * x * x / 120)
                : RegisterMath.Subtract(reciprocal, exponential) / 2,
            size <= maxCoshSeries ? RegisterMath.Add(1, x * x / 2) : RegisterMath.Add(reciprocal, exponential) / 2);
    }

    /// <summary>
    /// The hyperbolic functions for a circular function. Excel calculates it from the hyperbolic function of <c>i*z</c>.
    /// </summary>
    private static (double Sinh, double Cosh) GetHyperbolicOfNegative(double y)
    {
        var (sinh, cosh) = GetHyperbolic(-y);
        return (-sinh, cosh);
    }

    #endregion

    /// <summary>
    /// Multiply two parts. Excel changes a product to zero if it has less than the 53 bits of a double.
    /// </summary>
    private static double Product(double x, double y) => XLMath.ToZeroIfSubnormal(RegisterMath.Multiply(x, y));

    /// <summary>
    /// Divide two parts. Excel changes a quotient to zero if it has less than the 53 bits of a double.
    /// </summary>
    private static double Quotient(double x, double y) => XLMath.ToZeroIfSubnormal(RegisterMath.Divide(x, y));

    private ComplexNumber With(double real, double imaginary) => new(real, imaginary, Suffix);
}
