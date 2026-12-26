using System;
using System.Globalization;

namespace ClosedXML.Excel.CalcEngine.Functions
{
    internal static class XLMath
    {
        public static double Asinh(double x)
        {
            // The sum loses the digits of a negative number and of a number near zero.
            var size = Math.Abs(x);
            const double maxSeries = 1e-4;

            // The square of a larger number is too large for a double.
            const double maxSquare = 1e150;
            var result = size switch
            {
                < maxSeries => size - size * size * size / 6,
                <= maxSquare => Math.Log(size + Math.Sqrt(size * size + 1.0)),
                _ => Math.Log(size) + Math.Log(2)
            };
            return Math.CopySign(result, x);
        }

        public static double ACosh(double x)
        {
            return (Math.Log(x + Math.Sqrt((x * x) - 1.0)));
        }

        /// <summary>
        /// <see cref="ATanh"/> uses a series for a number that is nearer to zero than this value. The logarithm loses the
        /// digits of a small number. The results of Excel show the change at about this value.
        /// </summary>
        internal const double MaxSeriesATanh = 1.0285e-4;

        public static double ATanh(double x)
        {
            if (Math.Abs(x) < MaxSeriesATanh)
                return x + x * x * x / 3;

            return (Math.Log((1.0 + x) / (1.0 - x)) / 2.0);
        }

        public static double Csch(double x)
        {
            return (1.0 / Math.Sinh(x));
        }

        internal static OneOf<double, XLError> CombinChecked(CalcContext ctx, double number, double numberChosen)
        {
            if (number < 0 || numberChosen < 0)
                return XLError.NumberInvalid;

            var n = Math.Floor(number);
            var k = Math.Floor(numberChosen);

            // Parameter doesn't fit into int. That's how many multiplications Excel allows.
            if (n >= int.MaxValue || k >= int.MaxValue)
                return XLError.NumberInvalid;

            if (n < k)
                return XLError.NumberInvalid;

            var combinations = Combin(ctx, n, k);
            if (double.IsInfinity(combinations) || double.IsNaN(combinations))
                return XLError.NumberInvalid;

            return combinations;
        }

        internal static double Combin(CalcContext ctx, double n, double k)
        {
            // The shorter product has the same result, and it never gets larger than the result. The longer one can
            // overflow, e.g. for C(1000000,999999).
            k = Math.Min(k, n - k);
            if (k == 0) return 1;

            // Don't use recursion, malicious input could exhaust stack.
            // Don't calculate directly from factorials, could overflow.
            double result = 1;
            for (var i = 1; i <= k; i++, n--)
            {
                ctx.ThrowIfCancelled();

                // The product with n can be too large, although the quotient is not, e.g. for C(1029,514). Only then
                // divide first, because the division can have a remainder.
                var product = result * n;
                result = double.IsInfinity(product) ? result / i * n : product / i;

                // The result only grows, so stop when it is infinite.
                if (double.IsInfinity(result))
                    return result;
            }

            return result;
        }

        internal static double Factorial(double n)
        {
            n = Math.Truncate(n);
            var factorial = 1d;
            while (n > 1)
            {
                factorial *= n--;

                // n can be very large, stop when we reach infinity.
                if (double.IsInfinity(factorial))
                    return factorial;
            }

            return factorial;
        }

        /// <summary>
        /// The natural logarithm of <c>1+x</c>. It is also exact for a value that is so small that <c>1+x</c> loses digits.
        /// </summary>
        internal static double LogOnePlus(double x)
        {
            // The quotient removes the rounding error of the sum.
            var sum = 1 + x;
            return sum == 1 ? x : Math.Log(sum) * (x / (sum - 1));
        }

        /// <summary>
        /// The value of <c>exp(x)-1</c>. It is also exact for a value that is so small that the subtraction loses digits.
        /// </summary>
        internal static double ExpMinusOne(double x)
        {
            // The quotient removes the rounding error of the exponential.
            var exponential = Math.Exp(x);
            if (exponential == 1)
                return x;

            return exponential is 0 or double.PositiveInfinity ? exponential - 1 : (exponential - 1) * x / Math.Log(exponential);
        }

        /// <summary>
        /// The difference between the logarithm of a factorial and Stirling's approximation <c>ln(sqrt(2*pi*n)*(n/e)^n)</c>
        /// for a number greater than 0. If it is not a whole number, the factorial is <c>gamma(n+1)</c>.
        /// </summary>
        internal static double StirlingError(double n)
        {
            // The difference between the errors of two consecutive numbers.
            var error = 0d;
            for (; n < 10; ++n)
                error += (n + 0.5) * LogOnePlus(1 / n) - 1;

            // The next term of the series is less than 1E-16.
            var n2 = n * n;
            var series = 1 / 12d - (1 / 360d - (1 / 1260d - (1 / 1680d - (1 / 1188d - (691 / 360360d - 1 / 156d / n2) / n2) / n2) / n2) / n2) / n2;
            return error + series / n;
        }

        public static Boolean IsEven(Int32 value)
        {
            return Math.Abs(value % 2) == 0;
        }

        public static Boolean IsEven(double value)
        {
            // Check the number doesn't have any fractions and that it is even.
            // Due to rounding after division, only checking for % 2 could fail
            // for numbers really close to whole number.
            var hasNoFraction = value % 1 == 0;
            var isEven = value % 2 == 0;
            return hasNoFraction && isEven;
        }

        public static Boolean IsOdd(Int32 value)
        {
            return Math.Abs(value % 2) != 0;
        }

        public static Boolean IsOdd(double value)
        {
            var hasNoFraction = value % 1 == 0;
            var isOdd = value % 2 != 0;
            return hasNoFraction && isOdd;
        }

        /// <summary>
        /// Compare two numbers at 15 significant digits, like Excel. E.g. <c>0.1+0.2</c> is equal to <c>0.3</c>.
        /// </summary>
        public static int CompareAt15Digits(double left, double right)
        {
            if (left == right)
                return 0;

            // Rounding never changes the order, so numbers that differ well above 15 digits need no rounding.
            if (Math.Abs(left - right) > 1e-13 * Math.Max(Math.Abs(left), Math.Abs(right)))
                return left.CompareTo(right);

            return RoundHalfUpAt15Digits(left).CompareTo(RoundHalfUpAt15Digits(right));
        }

        /// <summary>
        /// Round a number to 15 significant digits. The format <c>G15</c> of .NET rounds 1000000000000005 down to the even digit,
        /// but Excel rounds it up.
        /// </summary>
        private static double RoundHalfUpAt15Digits(double value)
        {
            // The text has 21 digits, e.g. -1.00000000000000500000E+015.
            Span<char> text = stackalloc char[MaxDoubleTextLength];
            value.TryFormat(text, out var length, "E20", CultureInfo.InvariantCulture);
            var digits = text[..length];
            var point = digits.IndexOf('.');
            const int decimalPlaces = 14;
            var isTie = digits.Slice(point + 1 + decimalPlaces, 20 - decimalPlaces) is "500000";
            if (!isTie)
                return RoundToDigits(value, "G15");

            // A 6 rounds up in each case.
            digits[point + 1 + decimalPlaces] = '6';
            return RoundToDigits(double.Parse(digits, CultureInfo.InvariantCulture), "G15");
        }

        /// <summary>
        /// Get zero for the result of a multiplication or a division that has less than the 53 bits of a double. Excel does this
        /// for each such result, but not for an addition or a subtraction.
        /// </summary>
        internal static double ToZeroIfSubnormal(double result) => double.IsSubnormal(result) ? 0 : result;

        /// <summary>
        /// Is the number zero as a logical value and for <c>SIGN</c>? Excel uses zero also for a very small positive number.
        /// </summary>
        internal static bool IsZeroAsLogical(double number)
        {
            const double minPositive = 1e-309;
            return number is >= 0 and < minPositive;
        }

        /// <summary>
        /// Get zero if the result of an addition or a subtraction is almost zero, or else the result. Excel does this for the
        /// last operation of a formula, e.g. <c>0.1+0.2-0.3</c>.
        /// </summary>
        /// <remarks>
        /// The operands of an almost zero result differ by less than 8 units in the last place of the left operand. The rule comes
        /// from the results of Excel 16 for 406 pairs of numbers.
        /// </remarks>
        public static double ToZeroIfAlmostZero(double result, double left)
        {
            // A number has 53 significant bits. The difference of 8 units in the last place uses the last four bits.
            const int maxExponentDifference = 49;
            return left != 0 && Math.ILogB(result) < Math.ILogB(left) - maxExponentDifference
                ? 0
                : result;
        }

        /// <summary>
        /// The text of a number with 17 significant digits has at most 24 characters, e.g. <c>-1.2345678901234567E-308</c>.
        /// </summary>
        private const int MaxDoubleTextLength = 32;

        private static double RoundToDigits(double value, string format)
        {
            Span<char> text = stackalloc char[MaxDoubleTextLength];
            value.TryFormat(text, out var length, format, CultureInfo.InvariantCulture);
            return double.Parse(text[..length], CultureInfo.InvariantCulture);
        }

        internal static decimal ToDecimalAt15Digits(double value)
        {
            Span<char> text = stackalloc char[MaxDoubleTextLength];
            value.TryFormat(text, out var length, "G15", CultureInfo.InvariantCulture);
            return decimal.Parse(text[..length], NumberStyles.Float, CultureInfo.InvariantCulture);
        }

        /// <summary>
        /// Round down (toward zero) to a number of decimal digits. The error of a binary fraction doesn't change the
        /// result, e.g. <c>4.35</c> with 2 digits is <c>4.35</c>, although <c>4.35*100</c> is <c>434.99999999999994</c>.
        /// </summary>
        internal static double RoundDown(double value, double digits)
        {
            return RoundAtDigits(value, digits, Math.Truncate);
        }

        /// <summary>
        /// Round up (away from zero) to a number of decimal digits. The error of a binary fraction doesn't change the
        /// result, e.g. <c>1.1</c> with 2 digits is <c>1.1</c>, although <c>1.1*100</c> is <c>110.00000000000001</c>.
        /// </summary>
        internal static double RoundUp(double value, double digits)
        {
            return RoundAtDigits(value, digits, static x => x < 0 ? Math.Floor(x) : Math.Ceiling(x));
        }

        private static double RoundAtDigits(double value, double digits, Func<double, double> round)
        {
            digits = Math.Truncate(digits);
            if (value == 0)
                return 0;

            // Only a power of 10 with a positive exponent is exact, so divide for negative digits.
            var coef = Math.Pow(10, Math.Abs(digits));
            var scaled = digits < 0 ? value / coef : value * coef;

            // The quotient can be too small for a double, but it is not zero. It must round up to 1 and down to 0.
            if (scaled == 0)
                scaled = Math.CopySign(double.Epsilon, value);

            // The scaled value has 16 or more digits before the decimal point. There is nothing to round if the value has
            // only 16 digits, e.g. 4.1, or if the scaled value has no fraction. An infinite value also has no fraction.
            if (digits > 0 && Math.Abs(scaled) >= 1e15 && (Math.Truncate(scaled) == scaled || RoundToDigits(value, "G16") == value))
                return value;

            // The addition changes a negative zero to a zero.
            var rounded = round(SnapToInteger(scaled)) + 0.0;

            // The power of 10 can be infinite, and its product with zero is not a number.
            if (rounded == 0)
                return 0;

            return digits < 0 ? rounded * coef : rounded / coef;
        }

        /// <summary>
        /// Raise a number to a power. A negative number has a real power also for the reciprocal of an odd whole number, e.g.
        /// <c>(-8)^(1/3)</c>.
        /// </summary>
        /// <remarks>
        /// The result has the rounding errors of Excel, e.g. <c>8^(1/3)</c> is <c>1.9999999999999998</c>. Recorded results of Excel
        /// for Mac agree with these steps to the last digit. Excel for Windows has a different last digit for some powers.
        /// </remarks>
        internal static OneOf<double, XLError> Pow(double value, double power)
        {
            if (value == 0 && power <= 0)
                return power == 0 ? XLError.NumberInvalid : XLError.DivisionByZero;

            // The positive powers of 10 have no rounding error. Excel uses the exponent as a signed number of 32 bits, so
            // POWER(10,4294967068) is 1E-228.
            var size = Math.Abs(power);
            var positivePower = value == 10 && size == Math.Truncate(size) && size < uint.MaxValue
                ? ToZeroIfSubnormal(Math.Pow(value, unchecked((int)(uint)size)))
                : PowPositive(value, size);
            if (power > 0)
                return ToFinite(positivePower);

            return positivePower == 0 ? XLError.DivisionByZero : ToFinite(ToZeroIfSubnormal(1 / positivePower));

            static OneOf<double, XLError> ToFinite(double number) => double.IsFinite(number) ? number : XLError.NumberInvalid;
        }

        /// <returns>The power, or <c>NaN</c> if there is no real result.</returns>
        private static double PowPositive(double value, double power)
        {
            // A larger whole number has the steps of a fraction. A negative number then has no real result.
            if (power == Math.Truncate(power) && power < uint.MaxValue)
                return PowBySquares(value, (uint)power);

            if (value < 0)
            {
                // The reciprocal has the 15 digits of a number in a formula, e.g. it is 3 for 0.333333333333333.
                var root = RoundToDigits(1 / power, "G15");
                return root % 2 == 1 ? -PowPositive(-value, power) : double.NaN;
            }

            // Excel does not change a very small result of the logarithm to zero.
            return power == 0.5 ? Math.Sqrt(value) : Math.Exp(power * Math.Log(value));
        }

        private static double PowBySquares(double value, uint power)
        {
            var result = 1.0;
            for (var square = value; ; square = ToZeroIfSubnormal(square * square))
            {
                if ((power & 1) == 1)
                    result = ToZeroIfSubnormal(result * square);

                power >>= 1;
                if (power == 0)
                    return result;
            }
        }

        /// <summary>
        /// Remove the fraction of an argument that is a whole number, e.g. a count. Excel uses the next whole number if the
        /// value is nearly this number, e.g. <c>3</c> for <c>2.9999999</c>.
        /// </summary>
        internal static double ToWholeNumber(double value)
        {
            return IsNearlyWhole(value, out var nearest) ? nearest : Math.Truncate(value);
        }

        /// <summary>
        /// Round an argument down to a whole number, e.g. <c>-2</c> for <c>-1.5</c>. As in <see cref="ToWholeNumber"/>,
        /// Excel uses the next whole number if the value is nearly this number.
        /// </summary>
        internal static double ToLowerWholeNumber(double value)
        {
            // Excel adds 2^31 to the value. The sum has 21 binary places, or 22 for a negative value. The second part of each
            // number is from a first round of the sum to 80 bits.
            const double maxDifference = 1d / (1L << 22) + 1d / (1L << 33);
            const double maxDifferenceOfNegative = maxDifference / 2;
            var nearest = Math.Round(value);
            return Math.Abs(value - nearest) <= (value > 0 ? maxDifference : maxDifferenceOfNegative) ? nearest : Math.Floor(value);
        }

        private static bool IsNearlyWhole(double value, out double nearest)
        {
            const double maxDifference = 1d / (1 << 22);
            nearest = Math.Round(value);
            return Math.Abs(value - nearest) <= maxDifference;
        }

        /// <summary>
        /// Get the integer that a quotient or a product is without the errors of binary fractions. For example,
        /// <c>0.7/0.1</c> is <c>6.999999999999999</c>, but the result is <c>7</c>. Another value doesn't change.
        /// </summary>
        internal static double SnapToInteger(double value)
        {
            // The two operands and the operation have an error of 1.1E-16 each. A number with 15 significant digits
            // differs by 1E-15 or more from an integer, e.g. 0.999999999999999, so it doesn't change. A large value keeps
            // its real fraction, e.g. 900000000000000.6.
            const double relativeError = 5e-16;
            const double maxError = 0.2;
            var nearest = Math.Round(value);
            return Math.Abs(value - nearest) <= Math.Min(Math.Abs(value) * relativeError, maxError) ? nearest : value;
        }

        /// <summary>
        /// Multiply a step (e.g. a significance) with a whole number. A decimal step gives the decimal result, e.g.
        /// <c>3*0.1</c> is <c>0.3</c> and not <c>0.30000000000000004</c>.
        /// </summary>
        internal static double MultiplyStep(double count, double step)
        {
            // The decimal has all digits of a product of two such numbers.
            var isDecimalStep = Math.Abs(step) is >= 1e-13 and < 1e13 && RoundToDigits(step, "G15") == step;
            var product = isDecimalStep && Math.Abs(count) < 1e15
                ? (double)((decimal)count * ToDecimalAt15Digits(step))
                : count * step;

            // The result has no negative zero.
            return product == 0 ? 0 : product;
        }

        public static double Round(double value, double digits)
        {
            // A negative zero keeps its sign in a text, e.g. in FIXED(0*-1,14).
            if (value == 0)
                return 0;

            digits = Math.Truncate(digits);

            // The decimal below has 28 digits after the decimal point.
            if (digits > 27 || Math.Abs(value) < 1e-13)
                return RoundMantissa(value, digits);

            // Excel rounds the number with 15 significant digits, so ROUND(1.005,2) is 1.01, although
            // the double is 1.00499999999999989. The decimal gets the 15 significant digits from text,
            // because a cast from double is exact since .NET 11. Larger values use the double path to
            // keep their integer digits.
            if (Math.Abs(value) < 1e15 && digits >= -27)
            {
                var number = ToDecimalAt15Digits(value);
                decimal rounded;
                if (digits >= 0)
                {
                    rounded = Math.Round(number, (int)digits, MidpointRounding.AwayFromZero);
                }
                else
                {
                    var coef = ToDecimalAt15Digits(Math.Pow(10, -digits));
                    rounded = Math.Round(number / coef, MidpointRounding.AwayFromZero) * coef;
                }

                // Decimal keeps the sign of zero, e.g. ROUND(-0.001,2).
                return rounded == 0 ? 0 : (double)rounded;
            }

            if (digits < 0)
            {
                var coef = Math.Pow(10, Math.Abs(digits));
                var shifted = value / coef;
                shifted = Math.Round(shifted, 0, MidpointRounding.AwayFromZero);

                // if coef is infinity
                if (shifted == 0)
                    return 0;

                return shifted * coef;
            }

            // Math.Round multiplies the number by a power of 10, so it can change the whole digits of a number from 1E15.
            var whole = Math.Truncate(value);
            return whole + Math.Round(value - whole, (int)Math.Min(digits, 15), MidpointRounding.AwayFromZero);
        }

        /// <summary>
        /// Round the 15 significant digits of a number that is too small or has too many decimal digits for a decimal.
        /// </summary>
        private static double RoundMantissa(double value, double digits)
        {
            // The text is e.g. 1.23450000000000E-020.
            var text = value.ToString("E14", CultureInfo.InvariantCulture);
            var separator = text.IndexOf('E');
            var exponent = int.Parse(text.AsSpan(separator + 1), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture);
            var mantissaDigits = digits + exponent;
            if (mantissaDigits >= 14)
                return value;

            if (mantissaDigits < -1)
                return 0;

            // Divide by 10, so the rounding can also remove all digits, e.g. 6E-30 to 29 digits is 1E-29.
            var mantissa = decimal.Parse(text.AsSpan(0, separator), NumberStyles.Float, CultureInfo.InvariantCulture) / 10;
            var rounded = Math.Round(mantissa, (int)mantissaDigits + 1, MidpointRounding.AwayFromZero);
            if (rounded == 0)
                return 0;

            return double.Parse(string.Create(CultureInfo.InvariantCulture, $"{rounded}E{exponent + 1}"), CultureInfo.InvariantCulture);
        }
    }
}
