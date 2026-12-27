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

            return RoundTo15Digits(left).CompareTo(RoundTo15Digits(right));
        }

        /// <summary>
        /// Round a number to 15 significant digits. A half goes away from zero.
        /// </summary>
        internal static double RoundTo15Digits(double value)
        {
            return HasNoDigits(value) ? value : SignificantDigits.Read(value).ToDouble();
        }

        /// <summary>
        /// Get zero for the result of a multiplication or a division that has less than the 53 bits of a double. Excel does this
        /// for each such result, but not for an addition or a subtraction.
        /// </summary>
        internal static double ToZeroIfSubnormal(double result) => double.IsSubnormal(result) ? 0 : result;

        /// <summary>
        /// Excel compares only the first 16 bits of a positive number with zero. They are all zero below 2^-1026.
        /// </summary>
        private static readonly double MinPositive = Math.ScaleB(1, -1026);

        /// <summary>
        /// Is the number zero as a logical value and for <c>SIGN</c>? Excel uses zero also for a very small positive number.
        /// </summary>
        internal static bool IsZeroAsLogical(double number)
        {
            return number >= 0 && number < MinPositive;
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
        /// Round toward zero to a number of decimal places. The function uses the 15 digits of
        /// <see cref="SignificantDigits"/>, so <c>4.35</c> with 2 places is <c>4.35</c>.
        /// </summary>
        internal static double RoundDown(double value, double places)
        {
            if (HasNoDigits(value))
                return value;

            var digits = SignificantDigits.Read(value);
            return IsNearSmallestNumber(value, digits)
                ? Math.CopySign(ResultNearSmallestNumber, value)
                : RoundDown(digits, ToDirectedPlaces(places, out _), out _);
        }

        /// <summary>
        /// Round away from zero to a number of decimal places. The function uses the 15 digits of
        /// <see cref="SignificantDigits"/>, so <c>1.1</c> with 2 places is <c>1.1</c>.
        /// </summary>
        internal static OneOf<double, XLError> RoundUp(double value, double places)
        {
            if (HasNoDigits(value))
                return value;

            var count = ToDirectedPlaces(places, out var isInRange);
            var digits = SignificantDigits.Read(value);
            if (IsNearSmallestNumber(value, digits))
                return Math.CopySign(ResultNearSmallestNumber, value);

            var lower = RoundDown(digits, count, out var isExact);
            if (isExact)
                return lower;

            // Excel compares the removed part with zero. The part of a negative number is negative, so it is never zero.
            if (IsZeroAsLogical(ToZeroIfSubnormal(digits.ToDouble()) - lower))
                return lower;

            // Excel adds nothing if the number of places is too large. The smallest normal power of 10 is 1E-307.
            const int maxPlaces = 307;
            if (!isInRange && count < 0)
                return XLError.NumberInvalid;

            if (!isInRange || count > maxPlaces)
                return lower;

            // Excel adds the unit to the binary number, so ROUNDUP(-1.125,2) is -1.1300000000000001.
            Span<char> unitText = stackalloc char[MaxDoubleTextLength];
            unitText.TryWrite(CultureInfo.InvariantCulture, $"1E{-count}", out var length);
            return lower + Math.CopySign(double.Parse(unitText[..length], NumberStyles.Float, CultureInfo.InvariantCulture), value);
        }

        /// <summary>
        /// The recorded result of Excel for a number with the 15 digits 2.22507385850720E-308. Excel does not calculate the last
        /// digits exactly.
        /// </summary>
        private const double ResultNearSmallestNumber = 2.2250738585071984E-308;

        /// <summary>
        /// Is a normal double less than the smallest normal double after the round to 15 digits? Excel then gives
        /// <see cref="ResultNearSmallestNumber"/> for each number of places.
        /// </summary>
        private static bool IsNearSmallestNumber(double value, SignificantDigits digits)
        {
            // The conversion of the digits is slow, so first find the size of the number.
            const double maxValue = 2.3E-308;
            return Math.Abs(value) < maxValue && double.IsNormal(value) && double.IsSubnormal(digits.ToDouble());
        }

        /// <summary>
        /// Has the number no digits? A number in a formula can be too large, e.g. <c>1E999</c>.
        /// </summary>
        private static bool HasNoDigits(double value) => value == 0 || !double.IsFinite(value);

        private static double RoundDown(SignificantDigits digits, int places, out bool isExact)
        {
            var kept = Math.Clamp(places + digits.Magnitude + 1, 0, SignificantDigits.Count);
            return digits.Truncate(kept, out isExact);
        }

        /// <summary>
        /// Get the number of places that <c>ROUNDUP</c>, <c>ROUNDDOWN</c> and <c>TRUNC</c> use.
        /// </summary>
        /// <param name="places">The argument of the function.</param>
        /// <param name="isInRange">Is the number of places in the range of Excel? If not, Excel uses 100 places.</param>
        private static int ToDirectedPlaces(double places, out bool isInRange)
        {
            // Excel reads the lower 16 bits of a 32-bit number, e.g. 65537 places are 1 place.
            var size = Math.Truncate(Math.Abs(places));
            var count = size <= uint.MaxValue ? (uint)size & ushort.MaxValue : int.MaxValue;
            isInRange = count <= short.MaxValue;
            return Math.Sign(places) * (isInRange ? (int)count : 100);
        }

        /// <summary>
        /// Raise a number to a power. A negative number has a real power also for the reciprocal of an odd whole number, e.g.
        /// <c>(-8)^(1/3)</c>.
        /// </summary>
        /// <remarks>
        /// The result has the rounding errors of Excel, e.g. <c>8^(1/3)</c> is <c>1.9999999999999998</c>. Recorded results of Excel
        /// for Mac agree with these steps to the last digit. Excel for Windows has a different last digit for some powers.
        /// </remarks>
        internal static OneOf<double, XLError> Pow(double value, double power) => Pow(value, power, usesRegister: false);

        /// <inheritdoc cref="Pow(double, double)"/>
        /// <param name="value">The base.</param>
        /// <param name="power">The exponent.</param>
        /// <param name="usesRegister">Round each step two times, as Excel for Windows does. See <see cref="RegisterMath"/>.</param>
        internal static OneOf<double, XLError> Pow(double value, double power, bool usesRegister)
        {
            if (value == 0 && power <= 0)
                return power == 0 ? XLError.NumberInvalid : XLError.DivisionByZero;

            // The positive powers of 10 have no rounding error. Excel uses the exponent as a signed number of 32 bits, so
            // POWER(10,4294967068) is 1E-228.
            var size = Math.Abs(power);
            var positivePower = value == 10 && size == Math.Truncate(size) && size < uint.MaxValue
                ? ToZeroIfSubnormal(Math.Pow(value, unchecked((int)(uint)size)))
                : PowPositive(value, size, usesRegister);
            if (power > 0)
                return ToFinite(positivePower);

            return positivePower == 0 ? XLError.DivisionByZero : ToFinite(ToZeroIfSubnormal(usesRegister ? RegisterMath.Divide(1, positivePower) : 1 / positivePower));

            static OneOf<double, XLError> ToFinite(double number) => double.IsFinite(number) ? number : XLError.NumberInvalid;
        }

        /// <returns>The power, or <c>NaN</c> if there is no real result.</returns>
        private static double PowPositive(double value, double power, bool usesRegister)
        {
            // A larger whole number has the steps of a fraction. A negative number then has no real result.
            if (power == Math.Truncate(power) && power < uint.MaxValue)
                return PowBySquares(value, (uint)power, usesRegister);

            if (value < 0)
            {
                // The reciprocal has the 15 digits of a number in a formula, e.g. it is 3 for 0.333333333333333.
                var root = RoundToDigits(1 / power, "G15");
                return root % 2 == 1 ? -PowPositive(-value, power, usesRegister) : double.NaN;
            }

            // Excel does not change a very small result of the logarithm to zero.
            if (power == 0.5)
                return usesRegister ? RegisterMath.Sqrt(value) : Math.Sqrt(value);

            return Math.Exp(Multiply(power, Math.Log(value), usesRegister));
        }

        private static double PowBySquares(double value, uint power, bool usesRegister)
        {
            var result = 1.0;
            for (var square = value; ; square = ToZeroIfSubnormal(Multiply(square, square, usesRegister)))
            {
                if ((power & 1) == 1)
                    result = ToZeroIfSubnormal(Multiply(result, square, usesRegister));

                power >>= 1;
                if (power == 0)
                    return result;
            }
        }

        private static double Multiply(double x, double y, bool usesRegister) => usesRegister ? RegisterMath.Multiply(x, y) : x * y;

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
        /// Round a half away from zero to a number of decimal places. The function uses the 15 digits of
        /// <see cref="SignificantDigits"/>, so <c>1.005</c> with 2 places is <c>1.01</c>.
        /// </summary>
        public static double Round(double value, double places)
        {
            if (value == 0 || double.IsSubnormal(value))
                return 0;

            // A number in a formula can be too large, e.g. 1E999. It has no digits.
            if (!double.IsFinite(value))
                return value;

            var digits = SignificantDigits.Read(value);

            // Excel calculates the number of digits with 32 bits. The sum can be too large, e.g. ROUND(1.5,2147483647) is 0.
            var count = (int)Math.Clamp(ToWholeNumber(places), -int.MaxValue, int.MaxValue);
            var kept = unchecked(count + digits.Magnitude + 1);
            return kept < 0 ? 0 : digits.Round(Math.Min(kept, SignificantDigits.Count));
        }
    }
}
