using System;
using ClosedXML.Excel.CalcEngine.Functions;
using static ClosedXML.Excel.CalcEngine.Functions.SignatureAdapter;

namespace ClosedXML.Excel.CalcEngine
{
    internal static class Engineering
    {
        /// <summary>
        /// The maximum number of digits of a binary, octal or hexadecimal number.
        /// </summary>
        private const int MaxDigits = 10;

        /// <summary>
        /// The largest number of the functions for bits.
        /// </summary>
        private const double MaxBits = (1L << BitCount) - 1;

        /// <summary>
        /// The number of bits of <see cref="MaxBits"/>.
        /// </summary>
        private const int BitCount = 48;

        /// <summary>
        /// The largest number of bits of a shift.
        /// </summary>
        private const double MaxShift = 53;

        public static void Register(FunctionRegistry ce)
        {
            ce.RegisterFunction("BESSELI", 2, 2, WithoutOmitted(AdaptBessel(BesselFunctions.I)), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Returns the modified Bessel function In(x)
            ce.RegisterFunction("BESSELJ", 2, 2, WithoutOmitted(AdaptBessel(BesselFunctions.J, hasPhase: true)), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Returns the Bessel function Jn(x)
            ce.RegisterFunction("BESSELK", 2, 2, WithoutOmitted(AdaptBessel(BesselFunctions.K, onlyPositive: true)), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Returns the modified Bessel function Kn(x)
            ce.RegisterFunction("BESSELY", 2, 2, WithoutOmitted(AdaptBessel(BesselFunctions.Y, onlyPositive: true, hasPhase: true)), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Returns the Bessel function Yn(x)
            ce.RegisterFunction("BIN2DEC", 1, 1, AdaptLastOptional((ctx, number, _) => ToDecimal(ctx, number, 2)), FunctionFlags.Scalar); // Converts a binary number to decimal
            ce.RegisterFunction("BIN2HEX", 1, 2, WithoutOmitted(WithoutLastOmitted(AdaptLastOptional((ctx, number, places) => ConvertBase(ctx, number, 2, 16, places)), 1), 1), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Converts a binary number to hexadecimal
            ce.RegisterFunction("BIN2OCT", 1, 2, WithoutOmitted(WithoutLastOmitted(AdaptLastOptional((ctx, number, places) => ConvertBase(ctx, number, 2, 8, places)), 1), 1), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Converts a binary number to octal
            ce.RegisterFunction("BITAND", 2, 2, AdaptBits(static (x, y) => x & y), FunctionFlags.Scalar | FunctionFlags.Future); // Returns a bitwise 'And' of two numbers
            ce.RegisterFunction("BITLSHIFT", 2, 2, Adapt(static (_, number, shift) => ShiftLeft(number, shift)), FunctionFlags.Scalar | FunctionFlags.Future); // Returns a number shifted left by shift_amount bits
            ce.RegisterFunction("BITOR", 2, 2, AdaptBits(static (x, y) => x | y), FunctionFlags.Scalar | FunctionFlags.Future); // Returns a bitwise 'Or' of two numbers
            ce.RegisterFunction("BITRSHIFT", 2, 2, Adapt(static (_, number, shift) => ShiftLeft(number, -shift)), FunctionFlags.Scalar | FunctionFlags.Future); // Returns a number shifted right by shift_amount bits
            ce.RegisterFunction("BITXOR", 2, 2, AdaptBits(static (x, y) => x ^ y), FunctionFlags.Scalar | FunctionFlags.Future); // Returns a bitwise 'Exclusive Or' of two numbers
            ce.RegisterFunction("COMPLEX", 2, 3, WithoutOmitted(Complex, 2), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Converts real and imaginary coefficients into a complex number
            ce.RegisterFunction("CONVERT", 3, 3, WithoutOmitted(AdaptWithoutLogical(Convert), 3), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Converts a number from one measurement system to another
            ce.RegisterFunction("DEC2BIN", 1, 2, WithoutOmitted(WithoutLastOmitted(AdaptLastOptional((ctx, number, places) => ConvertBase(ctx, number, 10, 2, places)), 1), 1), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Converts a decimal number to binary
            ce.RegisterFunction("DEC2HEX", 1, 2, WithoutOmitted(WithoutLastOmitted(AdaptLastOptional((ctx, number, places) => ConvertBase(ctx, number, 10, 16, places)), 1), 1), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Converts a decimal number to hexadecimal
            ce.RegisterFunction("DEC2OCT", 1, 2, WithoutOmitted(WithoutLastOmitted(AdaptLastOptional((ctx, number, places) => ConvertBase(ctx, number, 10, 8, places)), 1), 1), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Converts a decimal number to octal
            ce.RegisterFunction("DELTA", 1, 2, WithoutOmitted(WithLastNumberFirst(AdaptNumbers(static (x, y) => x == (y ?? 0) ? 1 : 0))), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Tests whether two values are equal
            ce.RegisterFunction("ERF", 1, 2, WithoutOmitted(AdaptNumbers(static (x, y) => y is null ? ErrorFunction.Erf(x) : ErrorFunction.Erf(x, y.Value))), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Returns the error function
            ce.RegisterFunction("ERF.PRECISE", 1, 1, AdaptNumbers(static (x, _) => ErrorFunction.Erf(x)), FunctionFlags.Scalar | FunctionFlags.Future); // Returns the error function
            ce.RegisterFunction("ERFC", 1, 1, AdaptNumbers(static (x, _) => ErrorFunction.Erfc(x)), FunctionFlags.Scalar); // Returns the complementary error function
            ce.RegisterFunction("ERFC.PRECISE", 1, 1, AdaptNumbers(static (x, _) => ErrorFunction.Erfc(x)), FunctionFlags.Scalar | FunctionFlags.Future); // Returns the complementary ERF function integrated between x and infinity
            ce.RegisterFunction("GESTEP", 1, 2, WithoutOmitted(WithLastNumberFirst(AdaptNumbers(static (x, y) => x >= (y ?? 0) ? 1 : 0))), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Tests whether a number is greater than a threshold value
            ce.RegisterFunction("HEX2BIN", 1, 2, WithoutOmitted(WithoutLastOmitted(AdaptLastOptional((ctx, number, places) => ConvertBase(ctx, number, 16, 2, places)), 1), 1), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Converts a hexadecimal number to binary
            ce.RegisterFunction("HEX2DEC", 1, 1, AdaptLastOptional((ctx, number, _) => ToDecimal(ctx, number, 16)), FunctionFlags.Scalar); // Converts a hexadecimal number to decimal
            ce.RegisterFunction("HEX2OCT", 1, 2, WithoutOmitted(WithoutLastOmitted(AdaptLastOptional((ctx, number, places) => ConvertBase(ctx, number, 16, 8, places)), 1), 1), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Converts a hexadecimal number to octal
            ce.RegisterFunction("IMABS", 1, 1, AdaptComplex(static z => z.Modulus), FunctionFlags.Scalar); // Returns the absolute value(modulus) of a complex number
            ce.RegisterFunction("IMAGINARY", 1, 1, AdaptComplex(static z => z.Imaginary), FunctionFlags.Scalar); // Returns the imaginary coefficient of a complex number
            ce.RegisterFunction("IMARGUMENT", 1, 1, AdaptComplex(static z => z.Argument is { } angle ? angle : XLError.DivisionByZero), FunctionFlags.Scalar); // Returns the argument theta, an angle expressed in radians
            ce.RegisterFunction("IMCONJUGATE", 1, 1, AdaptComplex(static ComplexNumber? (z) => z.Conjugate()), FunctionFlags.Scalar); // Returns the complex conjugate of a complex number
            ce.RegisterFunction("IMCOS", 1, 1, AdaptComplex(static z => z.Cos()), FunctionFlags.Scalar); // Returns the cosine of a complex number
            ce.RegisterFunction("IMCOSH", 1, 1, AdaptComplex(static ComplexNumber? (z) => z.Cosh()), FunctionFlags.Scalar | FunctionFlags.Future); // Returns the hyperbolic cosine of a complex number
            ce.RegisterFunction("IMCOT", 1, 1, AdaptComplex(static z => z.Cot()), FunctionFlags.Scalar | FunctionFlags.Future); // Returns the cotangent of a complex number
            ce.RegisterFunction("IMCSC", 1, 1, AdaptComplex(static z => z.Csc()), FunctionFlags.Scalar | FunctionFlags.Future); // Returns the cosecant of a complex number
            ce.RegisterFunction("IMCSCH", 1, 1, AdaptComplex(static z => z.Csch()), FunctionFlags.Scalar | FunctionFlags.Future); // Returns the hyperbolic cosecant of a complex number
            ce.RegisterFunction("IMDIV", 2, 2, WithoutOmitted(AdaptComplex(static (x, y, suffix) => x.Divide(y, suffix))), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Returns the quotient of two complex numbers
            ce.RegisterFunction("IMEXP", 1, 1, AdaptComplex(static ComplexNumber? (z) => z.Exp()), FunctionFlags.Scalar); // Returns the exponential of a complex number
            ce.RegisterFunction("IMLN", 1, 1, AdaptComplex(static z => z.Log(1)), FunctionFlags.Scalar); // Returns the natural logarithm of a complex number
            ce.RegisterFunction("IMLOG10", 1, 1, AdaptComplex(static z => z.Log(ComplexNumber.Log10OfE)), FunctionFlags.Scalar); // Returns the base - 10 logarithm of a complex number
            ce.RegisterFunction("IMLOG2", 1, 1, AdaptComplex(static z => z.Log(ComplexNumber.Log2OfE)), FunctionFlags.Scalar); // Returns the base - 2 logarithm of a complex number
            ce.RegisterFunction("IMPOWER", 2, 2, WithoutOmitted(ImPower), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Returns a complex number raised to an integer power
            ce.RegisterFunction("IMPRODUCT", 1, 255, WithoutLaterOmitted(AdaptComplexList(new ComplexNumber(1, 0), static (x, y, suffix) => x.Multiply(y, suffix), XLError.IncompatibleValue)), FunctionFlags.Range | FunctionFlags.KeepsSingleValue, AllowRange.All); // Returns the product of from 2 to 255 complex numbers
            ce.RegisterFunction("IMREAL", 1, 1, AdaptComplex(static z => z.Real), FunctionFlags.Scalar); // Returns the real coefficient of a complex number
            ce.RegisterFunction("IMSEC", 1, 1, AdaptComplex(static z => z.Sec()), FunctionFlags.Scalar | FunctionFlags.Future); // Returns the secant of a complex number
            ce.RegisterFunction("IMSECH", 1, 1, AdaptComplex(static z => z.Sech()), FunctionFlags.Scalar | FunctionFlags.Future); // Returns the hyperbolic secant of a complex number
            ce.RegisterFunction("IMSIN", 1, 1, AdaptComplex(static z => z.Sin()), FunctionFlags.Scalar); // Returns the sine of a complex number
            ce.RegisterFunction("IMSINH", 1, 1, AdaptComplex(static ComplexNumber? (z) => z.Sinh()), FunctionFlags.Scalar | FunctionFlags.Future); // Returns the hyperbolic sine of a complex number
            ce.RegisterFunction("IMSQRT", 1, 1, AdaptComplex(static ComplexNumber? (z) => z.Sqrt()), FunctionFlags.Scalar); // Returns the square root of a complex number
            ce.RegisterFunction("IMSUB", 2, 2, WithoutOmitted(AdaptComplex(static (x, y, suffix) => x.Subtract(y, suffix))), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Returns the difference between two complex numbers
            ce.RegisterFunction("IMSUM", 1, 255, WithoutLaterOmitted(AdaptComplexList(default, static (x, y, suffix) => x.Add(y, suffix), XLError.NumberInvalid, ignoresBlank: true)), FunctionFlags.Range | FunctionFlags.KeepsSingleValue, AllowRange.All); // Returns the sum of complex numbers
            ce.RegisterFunction("IMTAN", 1, 1, AdaptComplex(static z => z.Tan()), FunctionFlags.Scalar | FunctionFlags.Future); // Returns the tangent of a complex number
            ce.RegisterFunction("OCT2BIN", 1, 2, WithoutOmitted(WithoutLastOmitted(AdaptLastOptional((ctx, number, places) => ConvertBase(ctx, number, 8, 2, places)), 1), 1), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Converts an octal number to binary
            ce.RegisterFunction("OCT2DEC", 1, 1, AdaptLastOptional((ctx, number, _) => ToDecimal(ctx, number, 8)), FunctionFlags.Scalar); // Converts an octal number to decimal
            ce.RegisterFunction("OCT2HEX", 1, 2, WithoutOmitted(WithoutLastOmitted(AdaptLastOptional((ctx, number, places) => ConvertBase(ctx, number, 8, 16, places)), 1), 1), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Converts an octal number to hexadecimal

            ce.RefuseRanges(
                "BESSELI", "BESSELJ", "BESSELK", "BESSELY", "BIN2DEC", "BIN2HEX", "BIN2OCT", "COMPLEX", "CONVERT",
                "DEC2BIN", "DEC2HEX", "DEC2OCT", "DELTA", "ERF", "ERF.PRECISE", "ERFC", "ERFC.PRECISE", "GESTEP",
                "HEX2BIN", "HEX2DEC", "HEX2OCT", "IMABS", "IMAGINARY", "IMARGUMENT", "IMCONJUGATE", "IMCOS",
                "IMCOSH", "IMCOT", "IMCSC", "IMCSCH", "IMDIV", "IMEXP", "IMLN", "IMLOG10", "IMLOG2", "IMPOWER",
                "IMPRODUCT", "IMREAL", "IMSEC", "IMSECH", "IMSIN", "IMSINH", "IMSQRT", "IMSUB", "IMSUM", "IMTAN",
                "OCT2BIN", "OCT2DEC", "OCT2HEX");
        }

        #region Adapters

        /// <summary>
        /// Adapt a function of a number and an optional number. A logical value is not a number.
        /// </summary>
        private static CalcEngineFunction AdaptNumbers(Func<double, double?, double> f)
        {
            return (ctx, args) =>
            {
                if (!ToNumberWithoutLogical(args[0], ctx).TryPickT0(out var x, out var error))
                    return error;

                if (args.Length == 1)
                    return f(x, null);

                return ToNumberWithoutLogical(args[1], ctx).TryPickT0(out var y, out error) ? f(x, y) : error;
            };
        }

        private static CalcEngineFunction AdaptBessel(Func<CalcContext, double, int, double> f, bool onlyPositive = false, bool hasPhase = false)
        {
            return AdaptWithoutLogical((ctx, x, order) =>
            {
                // A negative order is an error, also if its integer part is 0.
                if (order < 0)
                    return XLError.NumberInvalid;

                order = Math.Truncate(order);
                if (order > BesselFunctions.MaxOrder || (onlyPositive && x <= 0))
                    return XLError.NumberInvalid;

                if (hasPhase && BesselFunctions.IsTooLarge(x, order))
                    return XLError.NumberInvalid;

                return XLMath.ToZeroIfSubnormal(f(ctx, x, (int)order));
            });
        }

        private static CalcEngineFunction AdaptBits(Func<long, long, long> f)
        {
            return Adapt((_, x, y) => IsBits(x) && IsBits(y) ? f((long)x, (long)y) : XLError.NumberInvalid);
        }

        private static CalcEngineFunction AdaptComplex(Func<ComplexNumber, ScalarValue> f)
        {
            return (ctx, args) => TryGetComplex(args[0], ctx, out var number, out var error) ? f(number).ToAnyValue() : error;
        }

        /// <summary>
        /// Adapt a function of a complex number. Without a result, the result is <c>#NUM!</c>.
        /// </summary>
        private static CalcEngineFunction AdaptComplex(Func<ComplexNumber, ComplexNumber?> f)
        {
            return (ctx, args) => TryGetComplex(args[0], ctx, out var number, out var error) ? ToResult(f(number), ctx) : error;
        }

        /// <summary>
        /// Adapt a function of two complex numbers and the suffix of the result.
        /// </summary>
        private static CalcEngineFunction AdaptComplex(Func<ComplexNumber, ComplexNumber, char?, ComplexNumber?> f)
        {
            return (ctx, args) =>
            {
                if (!TryGetComplex(args[0], ctx, out var x, out var error) ||
                    !TryGetComplex(args[1], ctx, out var y, out error))
                    return error;

                if (!TryGetSuffix(x, y, out var suffix))
                    return XLError.NumberInvalid;

                return ToResult(f(x, y, suffix), ctx);
            };
        }

        /// <summary>
        /// Adapt a function that combines all complex numbers of the arguments. A blank cell is 0.
        /// </summary>
        /// <param name="start">The number that the function combines with the first value.</param>
        /// <param name="f">The function of two complex numbers and the suffix of the result.</param>
        /// <param name="errorOfLargeNumber">The error for a result that is too large after a number. After a text, it is always <c>#VALUE!</c>.</param>
        /// <param name="ignoresBlank">Does a blank cell not change the result? If not, a blank cell is 0 for the function.</param>
        private static CalcEngineFunction AdaptComplexList(ComplexNumber start, Func<ComplexNumber, ComplexNumber, char?, ComplexNumber> f, XLError errorOfLargeNumber, bool ignoresBlank = false)
        {
            return (ctx, args) =>
            {
                var result = start;
                var blankCount = 0L;
                foreach (var arg in args)
                {
                    // Excel does not accept a union, e.g. IMSUM((A1,B1)).
                    if (arg.IsUnion)
                        return XLError.IncompatibleValue;

                    // A reference can have all cells of a sheet, so read only the cells with a value and count the others.
                    blankCount += CountValues(arg);
                    var readCount = 0L;
                    foreach (var value in ctx.GetNonBlankValues(arg))
                    {
                        ctx.ThrowIfCancelled();
                        blankCount--;
                        readCount++;
                        if (!TryGetComplex(value, ctx, out var number, out var error))
                            return error;

                        if (!TryGetSuffix(result, number, out var suffix))
                            return XLError.IncompatibleValue;

                        var next = f(result, number, suffix);
                        if (!next.IsFinite && !ignoresBlank && blankCount > 0 && HasBlankBefore(ctx, arg, readCount))
                            next = f(result, default, suffix);

                        if (!next.IsFinite)
                            return value.IsText ? XLError.IncompatibleValue : errorOfLargeNumber;

                        result = next;
                    }

                    // The product is 0 for the next arguments, so it can't become too large.
                    if (blankCount > 0 && !ignoresBlank)
                        result = f(result, default, result.Suffix);
                }

                return ToResult(result, ctx);
            };

            // A product is 0 after a blank cell, so the next numbers can't make it too large.
            static bool HasBlankBefore(CalcContext ctx, in AnyValue arg, long count)
            {
                foreach (var value in ctx.GetAllValues(arg))
                {
                    ctx.ThrowIfCancelled();
                    if (value.IsBlank)
                        return true;

                    if (--count == 0)
                        break;
                }

                return false;
            }

            static long CountValues(in AnyValue arg)
            {
                if (arg.TryPickScalar(out _, out var collection))
                    return 1;

                return collection.TryPickT0(out var array, out var reference) ? (long)array.Width * array.Height : reference.NumberOfCells;
            }
        }

        private static bool TryGetComplex(in AnyValue value, CalcContext ctx, out ComplexNumber number, out XLError error)
        {
            number = default;
            return ToScalarValue(value, ctx).TryPickT0(out var scalar, out error) && TryGetComplex(scalar, ctx, out number, out error);
        }

        private static bool TryGetComplex(ScalarValue value, CalcContext ctx, out ComplexNumber number, out XLError error)
        {
            number = default;
            if (value.IsLogical)
            {
                error = XLError.IncompatibleValue;
                return false;
            }

            if (value.TryPickText(out var text, out error))
            {
                // The decimal separator depends on the culture.
                CalculationRecorder.Current?.LocaleIfDigit(text);
                error = XLError.NumberInvalid;
                return ComplexNumber.TryParse(text, ctx, out number);
            }

            if (value.IsError)
                return false;

            number = new ComplexNumber(value.TryPickNumber(out var real) ? real : 0, 0);
            return true;
        }

        /// <summary>
        /// Get the suffix for a result. The complex numbers must have the same suffix. A real number has none.
        /// </summary>
        private static bool TryGetSuffix(ComplexNumber x, ComplexNumber y, out char? suffix)
        {
            suffix = x.Suffix ?? y.Suffix;
            return y.Suffix is null || y.Suffix == suffix;
        }

        private static AnyValue ToResult(ComplexNumber? result, CalcContext ctx)
        {
            return result?.ToText(ctx.Culture) is { } text ? text : XLError.NumberInvalid;
        }

        #endregion

        private static bool IsBits(double number) => number is >= 0 and <= MaxBits && number == Math.Truncate(number);

        /// <param name="number">The number with the bits.</param>
        /// <param name="shift">The number of bits. A negative number is a shift to the right.</param>
        private static ScalarValue ShiftLeft(double number, double shift)
        {
            if (!IsBits(number))
                return XLError.NumberInvalid;

            if (number == 0)
                return 0;

            shift = Math.Truncate(shift);
            if (Math.Abs(shift) > MaxShift)
                return XLError.NumberInvalid;

            // No bit of the number stays in the 48 bits of the result.
            if (shift > BitCount)
                return 0;

            var result = Math.Floor(Math.ScaleB(number, (int)shift));
            return result <= MaxBits ? result : XLError.NumberInvalid;
        }

        private static AnyValue Complex(CalcContext ctx, Span<AnyValue> args)
        {
            // Excel reads the suffix before the coefficients.
            var suffix = 'i';
            if (args.Length > 2)
            {
                if (!ToScalarValue(args[2], ctx).TryPickT0(out var suffixValue, out var suffixError))
                    return suffixError;

                // An omitted suffix, a blank cell or an empty text is the default.
                if (!suffixValue.IsBlank)
                {
                    if (!suffixValue.ToText(ctx.Culture).TryPickT0(out var suffixText, out suffixError))
                        return suffixError;

                    if (suffixText is not ("" or "i" or "j"))
                        return XLError.IncompatibleValue;

                    if (suffixText == "j")
                        suffix = 'j';
                }
            }

            if (!ToNumberWithoutLogical(args[0], ctx).TryPickT0(out var real, out var error))
                return error;

            if (!ToNumberWithoutLogical(args[1], ctx).TryPickT0(out var imaginary, out error))
                return error;

            return ToResult(new ComplexNumber(real, imaginary, suffix), ctx);
        }

        private static AnyValue ImPower(CalcContext ctx, Span<AnyValue> args)
        {
            if (!TryGetComplex(args[0], ctx, out var number, out var error))
                return error;

            if (!ToNumberWithoutLogical(args[1], ctx).TryPickT0(out var power, out error))
                return error;

            return ToResult(number.Power(power), ctx);
        }

        private static ScalarValue Convert(CalcContext ctx, double number, string fromUnit, string toUnit)
        {
            return UnitConverter.Convert(number, fromUnit, toUnit) is { } converted
                ? converted
                : XLError.NoValueAvailable;
        }

        /// <summary>
        /// Convert a number from one numeral system to a text in another. A negative number is in two's complement
        /// notation with 10 digits.
        /// </summary>
        /// <param name="ctx">Calculation context.</param>
        /// <param name="value">The number, or a text with the digits of the number.</param>
        /// <param name="fromBase">Base of <paramref name="value"/>.</param>
        /// <param name="toBase">Base of the result.</param>
        /// <param name="places">Minimum number of digits. A negative number always has 10 digits.</param>
        private static ScalarValue ConvertBase(CalcContext ctx, ScalarValue value, int fromBase, int toBase, double? places)
        {
            // Excel checks the number of digits first, also for a negative number and for an error.
            if (places is < 1 or >= MaxDigits + 1)
                return XLError.NumberInvalid;

            if (!ToDecimal(ctx, value, fromBase).TryPickNumber(out var number, out var error))
                return error;

            var modulus = GetModulus(toBase);
            number = Math.Truncate(number);
            if (number < -modulus / 2 || number >= modulus / 2)
                return XLError.NumberInvalid;

            var remaining = (long)number;
            var minimumLength = 1;
            if (remaining < 0)
            {
                remaining += modulus;
            }
            else if (places is not null)
            {
                minimumLength = (int)places.Value;
            }

            Span<char> digits = stackalloc char[MaxDigits];
            var start = MaxDigits;
            do
            {
                digits[--start] = "0123456789ABCDEF"[(int)(remaining % toBase)];
                remaining /= toBase;
            } while (remaining > 0);

            var length = MaxDigits - start;
            if (places is not null && number >= 0 && length > minimumLength)
                return XLError.NumberInvalid;

            while (length < minimumLength)
            {
                digits[--start] = '0';
                length++;
            }

            return digits[start..].ToString();
        }

        /// <summary>
        /// Convert a number or a text with digits in the base to a decimal number.
        /// </summary>
        private static ScalarValue ToDecimal(CalcContext ctx, ScalarValue value, int fromBase)
        {
            if (value.IsLogical)
                return XLError.IncompatibleValue;

            if (fromBase == 10)
                return value.ToNumber(ctx).TryPickT0(out var decimalNumber, out var numberError) ? decimalNumber : numberError;

            if (!value.ToText(ctx.Culture).TryPickT0(out var text, out var error))
                return error;

            if (text.Length > MaxDigits)
                return XLError.NumberInvalid;

            var number = 0L;
            foreach (var c in text)
            {
                var digit = c switch
                {
                    >= '0' and <= '9' => c - '0',
                    >= 'A' and <= 'F' => c - 'A' + 10,
                    >= 'a' and <= 'f' => c - 'a' + 10,
                    _ => int.MaxValue,
                };
                if (digit >= fromBase)
                    return XLError.NumberInvalid;

                number = number * fromBase + digit;
            }

            // The upper half of the numbers with 10 digits are the negative numbers.
            var modulus = GetModulus(fromBase);
            return number >= modulus / 2 ? number - modulus : number;
        }

        /// <summary>
        /// The number of different numbers with <see cref="MaxDigits"/> digits.
        /// </summary>
        private static long GetModulus(int numeralBase) => (long)Math.Pow(numeralBase, MaxDigits);
    }
}
