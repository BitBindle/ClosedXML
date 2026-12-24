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

        public static void Register(FunctionRegistry ce)
        {
            // BESSELI Returns the modified Bessel function In(x)
            // BESSELJ Returns the Bessel function Jn(x)
            // BESSELK Returns the modified Bessel function Kn(x)
            // BESSELY Returns the Bessel function Yn(x)
            ce.RegisterFunction("BIN2DEC", 1, 1, AdaptLastOptional((ctx, number, _) => ToDecimal(ctx, number, 2)), FunctionFlags.Scalar); // Converts a binary number to decimal
            ce.RegisterFunction("BIN2HEX", 1, 2, AdaptLastOptional((ctx, number, places) => ConvertBase(ctx, number, 2, 16, places)), FunctionFlags.Scalar); // Converts a binary number to hexadecimal
            ce.RegisterFunction("BIN2OCT", 1, 2, AdaptLastOptional((ctx, number, places) => ConvertBase(ctx, number, 2, 8, places)), FunctionFlags.Scalar); // Converts a binary number to octal
            // BITAND Returns a bitwise 'And' of two numbers
            // BITLSHIFT Returns a number shifted left by shift_amount bits
            // BITOR Returns a bitwise 'Or' of two numbers
            // BITRSHIFT Returns a number shifted right by shift_amount bits
            // BITXOR Returns a bitwise 'Exclusive Or' of two numbers
            // COMPLEX Converts real and imaginary coefficients into a complex number
            ce.RegisterFunction("CONVERT", 3, 3, AdaptWithoutLogical(Convert), FunctionFlags.Scalar); // Converts a number from one measurement system to another
            ce.RegisterFunction("DEC2BIN", 1, 2, AdaptLastOptional((ctx, number, places) => ConvertBase(ctx, number, 10, 2, places)), FunctionFlags.Scalar); // Converts a decimal number to binary
            ce.RegisterFunction("DEC2HEX", 1, 2, AdaptLastOptional((ctx, number, places) => ConvertBase(ctx, number, 10, 16, places)), FunctionFlags.Scalar); // Converts a decimal number to hexadecimal
            ce.RegisterFunction("DEC2OCT", 1, 2, AdaptLastOptional((ctx, number, places) => ConvertBase(ctx, number, 10, 8, places)), FunctionFlags.Scalar); // Converts a decimal number to octal
            // DELTA Tests whether two values are equal
            // ERF Returns the error function
            // ERF.PRECISE Returns the error function
            // ERFC Returns the complementary error function
            // ERFC.PRECISE Returns the complementary ERF function integrated between x and infinity
            // GESTEP Tests whether a number is greater than a threshold value
            ce.RegisterFunction("HEX2BIN", 1, 2, AdaptLastOptional((ctx, number, places) => ConvertBase(ctx, number, 16, 2, places)), FunctionFlags.Scalar); // Converts a hexadecimal number to binary
            ce.RegisterFunction("HEX2DEC", 1, 1, AdaptLastOptional((ctx, number, _) => ToDecimal(ctx, number, 16)), FunctionFlags.Scalar); // Converts a hexadecimal number to decimal
            ce.RegisterFunction("HEX2OCT", 1, 2, AdaptLastOptional((ctx, number, places) => ConvertBase(ctx, number, 16, 8, places)), FunctionFlags.Scalar); // Converts a hexadecimal number to octal
            // IMABS Returns the absolute value(modulus) of a complex number
            // IMAGINARY Returns the imaginary coefficient of a complex number
            // IMARGUMENT Returns the argument theta, an angle expressed in radians
            // IMCONJUGATE Returns the complex conjugate of a complex number
            // IMCOS Returns the cosine of a complex number
            // IMCOSH Returns the hyperbolic cosine of a complex number
            // IMCOT Returns the cotangent of a complex number
            // IMCSC Returns the cosecant of a complex number
            // IMCSCH Returns the hyperbolic cosecant of a complex number
            // IMDIV Returns the quotient of two complex numbers
            // IMEXP Returns the exponential of a complex number
            // IMLN Returns the natural logarithm of a complex number
            // IMLOG10 Returns the base - 10 logarithm of a complex number
            // IMLOG2 Returns the base - 2 logarithm of a complex number
            // IMPOWER Returns a complex number raised to an integer power
            // IMPRODUCT Returns the product of from 2 to 255 complex numbers
            // IMREAL Returns the real coefficient of a complex number
            // IMSEC Returns the secant of a complex number
            // IMSECH Returns the hyperbolic secant of a complex number
            // IMSIN Returns the sine of a complex number
            // IMSINH Returns the hyperbolic sine of a complex number
            // IMSQRT Returns the square root of a complex number
            // IMSUB Returns the difference between two complex numbers
            // IMSUM Returns the sum of complex numbers
            // IMTAN Returns the tangent of a complex number
            ce.RegisterFunction("OCT2BIN", 1, 2, AdaptLastOptional((ctx, number, places) => ConvertBase(ctx, number, 8, 2, places)), FunctionFlags.Scalar); // Converts an octal number to binary
            ce.RegisterFunction("OCT2DEC", 1, 1, AdaptLastOptional((ctx, number, _) => ToDecimal(ctx, number, 8)), FunctionFlags.Scalar); // Converts an octal number to decimal
            ce.RegisterFunction("OCT2HEX", 1, 2, AdaptLastOptional((ctx, number, places) => ConvertBase(ctx, number, 8, 16, places)), FunctionFlags.Scalar); // Converts an octal number to hexadecimal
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
        /// <param name="places">Minimum number of digits. It has no effect on a negative number.</param>
        private static ScalarValue ConvertBase(CalcContext ctx, ScalarValue value, int fromBase, int toBase, double? places)
        {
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
                if (places.Value is < 1 or >= MaxDigits + 1)
                    return XLError.NumberInvalid;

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
                return value.ToNumber(ctx.Culture, ctx.TimeProvider).TryPickT0(out var decimalNumber, out var numberError) ? decimalNumber : numberError;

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
