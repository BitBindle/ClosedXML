using System;
using System.Globalization;

namespace ClosedXML.Excel.CalcEngine.Functions
{
    internal static class XLMath
    {
        /// <summary>
        /// The number of combinations with the steps of Excel: the product of <c>(n-k+i-1)/i</c> for <c>i</c> from 2 to
        /// <c>k</c>, and then the product with <c>n</c>.
        /// </summary>
        /// <param name="ctx">The context of the calculation.</param>
        /// <param name="n">The whole number of the items.</param>
        /// <param name="k">The whole number of the chosen items. It is not larger than <paramref name="n"/>.</param>
        /// <returns>The number of combinations. It is infinite if it is too large.</returns>
        internal static double Combin(CalcContext ctx, double n, double k)
        {
            // The shorter product has the same result, and its factors are not less than 1.
            k = Math.Min(k, n - k);
            if (k == 0)
                return 1;

            var result = 1d;
            for (var i = 2d; i <= k; i++)
            {
                ctx.ThrowIfCancelled();
                result = RegisterMath.Multiply(result, RegisterMath.Divide(n - k + i - 1, i));
                if (double.IsInfinity(result))
                    return result;
            }

            return RegisterMath.Multiply(result, n);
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
        /// The operators for a comparison do not round the second number from this limit, 2^1023.
        /// </summary>
        private const double MinNotRounded = 8.98846567431158e307;

        /// <summary>
        /// Compare two numbers at 15 significant digits, as the operators of Excel do. E.g. <c>0.1+0.2</c> is equal to <c>0.3</c>.
        /// </summary>
        public static int CompareAt15Digits(double left, double right)
        {
            if (left == right)
                return 0;

            // Excel does not round the second number if it is near the largest number. A number near the smallest number has no digits.
            if (!double.IsNormal(left) || !double.IsNormal(right) || Math.Abs(right) >= MinNotRounded)
                return left.CompareTo(right);

            // Rounding never changes the order, so numbers that differ well above 15 digits need no rounding.
            if (left > 0 != right > 0 || Math.Abs(left - right) > 1e-13 * Math.Max(Math.Abs(left), Math.Abs(right)))
                return left.CompareTo(right);

            var hasSameDigits = SignificantDigits.ReadWithEstimate(left).HasSameDigits(SignificantDigits.ReadWithEstimate(right));
            return hasSameDigits ? 0 : left.CompareTo(right);
        }

        /// <summary>
        /// Compare a number with the number of a criterion, e.g. of <c>COUNTIF</c>. It is the same as
        /// <see cref="CompareAt15Digits"/>, but Excel also rounds the numbers near the largest number.
        /// </summary>
        internal static int CompareWithCriterion(double number, double criterion)
        {
            var size = Math.Max(Math.Abs(number), Math.Abs(criterion));
            if (!(size >= MinNotRounded) || !double.IsNormal(number) || !double.IsNormal(criterion))
                return CompareAt15Digits(number, criterion);

            return SignificantDigits.Read(number).ToDouble() == SignificantDigits.Read(criterion).ToDouble() ? 0 : number.CompareTo(criterion);
        }

        /// <summary>
        /// Round a number to 15 significant digits. A half goes away from zero. As in Excel, a few numbers near 1E-146 and
        /// 1E-292 keep 16 digits.
        /// </summary>
        internal static double RoundTo15Digits(double value)
        {
            return HasNoDigits(value) ? value : SignificantDigits.ReadWithEstimate(value).ToDoubleWithZeros();
        }

        /// <summary>
        /// Get zero for the result of a multiplication or a division that has less than the 53 bits of a double. Excel does this
        /// for each such result, but not for an addition or a subtraction.
        /// </summary>
        internal static double ToZeroIfSubnormal(double result) => double.IsSubnormal(result) ? 0 : result;

        /// <summary>
        /// Divide two numbers as the operator <c>/</c> does. A divisor below 2.2250738585072014E-308 is a zero for Excel.
        /// </summary>
        internal static OneOf<double, XLError> Divide(double dividend, double divisor)
        {
            if (divisor == 0 || double.IsSubnormal(divisor))
                return XLError.DivisionByZero;

            return ToZeroIfSubnormal(RegisterMath.Divide(dividend, divisor));
        }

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

            var digits = SignificantDigits.ReadDirected(value, out _);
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
            var digits = SignificantDigits.ReadDirected(value, out var longNumber);
            if (IsNearSmallestNumber(value, digits))
                return Math.CopySign(ResultNearSmallestNumber, value);

            var lower = RoundDown(digits, count, out var isExact);
            var hasLongNumber = !double.IsNaN(longNumber);
            if (hasLongNumber ? longNumber == Math.Abs(lower) : isExact)
                return lower;

            // Excel compares the removed part with zero. The part of a negative number is negative, so it is never zero.
            if (!hasLongNumber && IsZeroAsLogical(ToZeroIfSubnormal(digits.ToDouble()) - lower))
                return lower;

            // Excel adds nothing if the number of places is too large. The smallest normal power of 10 is 1E-307.
            const int maxPlaces = 307;
            if (!isInRange && count < 0)
                return XLError.NumberInvalid;

            if (!isInRange || count > maxPlaces)
                return lower;

            // Excel adds the unit to the binary number, so ROUNDUP(-1.125,2) is -1.1300000000000001.
            return RegisterMath.Add(lower, Math.CopySign(PowOfTen(-count), value));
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
        /// Has the number no digits? A number in a formula can be too large, e.g. <c>1E999</c>. Excel also has no digits for a
        /// number that is less than the smallest normal number.
        /// </summary>
        private static bool HasNoDigits(double value) => !double.IsNormal(value);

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
        /// Raise a number to a power for the operator <c>^</c> and for <c>POWER</c>. For the exponent 0, Excel uses zero for a
        /// very small positive number. <c>SERIESSUM</c> does not do this.
        /// </summary>
        internal static OneOf<double, XLError> Power(double value, double power)
        {
            return power == 0 && IsZeroAsLogical(value) ? XLError.NumberInvalid : Pow(value, power);
        }

        /// <summary>
        /// Raise a number to a power. A negative number has a real power also for the reciprocal of an odd whole number, e.g.
        /// <c>(-8)^(1/3)</c>.
        /// </summary>
        /// <remarks>
        /// The result has the rounding errors of Excel for Windows, e.g. <c>8^(1/3)</c> is <c>1.9999999999999998</c>. See
        /// <see cref="RegisterMath"/>.
        /// </remarks>
        internal static OneOf<double, XLError> Pow(double value, double power)
        {
            if (value == 0 && power <= 0)
                return power == 0 ? XLError.NumberInvalid : XLError.DivisionByZero;

            // Excel uses the exponent of 10 as a signed number of 32 bits, so POWER(10,4294967068) is 1E-228.
            var size = Math.Abs(power);
            var positivePower = value == 10 && size == Math.Truncate(size) && size < uint.MaxValue
                ? PowOfTen(unchecked((int)(uint)size))
                : PowPositive(value, size);
            if (power > 0)
                return ToFinite(positivePower);

            return positivePower == 0 ? XLError.DivisionByZero : ToFinite(ToZeroIfSubnormal(RegisterMath.Divide(1, positivePower)));

            // The sum changes a negative zero to zero.
            static OneOf<double, XLError> ToFinite(double number) => double.IsFinite(number) ? number + 0.0 : XLError.NumberInvalid;
        }

        /// <summary>
        /// Get a power of 10 without the errors of a product.
        /// </summary>
        internal static double PowOfTen(int exponent)
        {
            // Excel rounds the power to 64 bits and then to 53 bits. Only this result is not the nearest number.
            const int differentExponent = 126;
            if (exponent == differentExponent)
                return 1.0000000000000001E126;

            // Math.Pow does not give the nearest number for each exponent, e.g. for 210.
            Span<char> text = stackalloc char[MaxDoubleTextLength];
            text.TryWrite(CultureInfo.InvariantCulture, $"1E{exponent}", out var length);
            return ToZeroIfSubnormal(double.Parse(text[..length], NumberStyles.Float, CultureInfo.InvariantCulture));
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
                var root = RoundTo15Digits(RegisterMath.Divide(1, power));
                return root % 2 == 1 ? -PowPositive(-value, power) : double.NaN;
            }

            if (value == 0)
                return 0;

            if (power == 0.5)
                return RegisterMath.Sqrt(value);

            // Excel does not change a very small result of the logarithm to zero. An exponent that is too large gives an infinite
            // power, also for a value below 1.
            var exponent = RegisterMath.Multiply(power, ElementaryMath.Log(value));
            return double.IsInfinity(exponent) ? double.PositiveInfinity : RegisterMath.Exp(exponent);
        }

        internal static double PowBySquares(double value, uint power)
        {
            var result = 1.0;
            for (var square = value; ; square = ToZeroIfSubnormal(RegisterMath.Multiply(square, square)))
            {
                if ((power & 1) == 1)
                    result = ToZeroIfSubnormal(RegisterMath.Multiply(result, square));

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
