// Keep this file CodeMaid organised and cleaned
using ClosedXML.Excel.CalcEngine.Functions;
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Text;
using static ClosedXML.Excel.CalcEngine.Functions.SignatureAdapter;

namespace ClosedXML.Excel.CalcEngine
{
    internal static class MathTrig
    {
        /// <summary>
        /// The trigonometric functions have no result for this angle and for larger angles.
        /// </summary>
        internal const double MaxAngle = 1 << 27;

        /// <summary>
        /// Maximum integer number that can be precisely represented in a double.
        /// Calculated as <c>Math.Pow(2, 53) - 1</c>, but use literal to make it
        /// constant (=usable in pattern matching).
        /// </summary>
        private const double MaxDoubleInt = 9007199254740991;

        /// <summary>
        /// <c>GCD</c> and <c>LCM</c> accept numbers and results up to 2^53.
        /// </summary>
        private const double MaxDivisorNumber = 9007199254740992;

        private static readonly Random _rnd = new Random();

        /// <summary>
        /// Key: roman form. Value: A collection of subtract symbols and subtract value.
        /// Collection is sorted by subtract value in descending order.
        /// </summary>
        private static readonly Lazy<IReadOnlyDictionary<int, IReadOnlyList<(string Symbol, int Value)>>> RomanForms = new(BuildRomanForms);

        private static readonly IReadOnlyDictionary<char, int> RomanSymbolValues = new Dictionary<char, int>
        {
            {'I', 1},
            {'V', 5},
            {'X', 10},
            {'L', 50},
            {'C', 100},
            {'D', 500},
            {'M', 1000}
        };

        #region Register

        public static void Register(FunctionRegistry ce)
        {
            ce.RegisterFunction("ABS", 1, 1, Adapt(Abs), FunctionFlags.Scalar);
            ce.RegisterFunction("ACOS", 1, 1, Adapt(Acos), FunctionFlags.Scalar);
            ce.RegisterFunction("ACOSH", 1, 1, Adapt(Acosh), FunctionFlags.Scalar);
            ce.RegisterFunction("ACOT", 1, 1, Adapt(Acot), FunctionFlags.Scalar | FunctionFlags.Future);
            ce.RegisterFunction("ACOTH", 1, 1, Adapt(Acoth), FunctionFlags.Scalar | FunctionFlags.Future);
            ce.RegisterFunction("AGGREGATE", 3, 255, Aggregate, FunctionFlags.Range | FunctionFlags.ArrayParameters | FunctionFlags.Future, AllowRange.Except, 0, 1); // Returns an aggregate of values, and can ignore hidden rows and errors
            ce.RegisterFunction("ARABIC", 1, 1, Adapt(Arabic), FunctionFlags.Scalar | FunctionFlags.Future);
            ce.RegisterFunction("ASIN", 1, 1, Adapt(Asin), FunctionFlags.Scalar);
            ce.RegisterFunction("ASINH", 1, 1, Adapt(Asinh), FunctionFlags.Scalar);
            ce.RegisterFunction("ATAN", 1, 1, Adapt(Atan), FunctionFlags.Scalar);
            ce.RegisterFunction("ATAN2", 2, 2, Adapt(Atan2), FunctionFlags.Scalar);
            ce.RegisterFunction("ATANH", 1, 1, Adapt(Atanh), FunctionFlags.Scalar);
            ce.RegisterFunction("BASE", 2, 3, WithoutLastOmitted(AdaptLastOptional(Base, 1), 2), FunctionFlags.Scalar | FunctionFlags.Future | FunctionFlags.KeepsSingleValue);
            ce.RegisterFunction("CEILING", 2, 2, Adapt(Ceiling), FunctionFlags.Scalar);
            ce.RegisterFunction("CEILING.PRECISE", 1, 2, AdaptLastOptional(static (CalcContext _, double number, double significance) => CeilingMath(number, significance, 0), 1), FunctionFlags.Scalar | FunctionFlags.Future); // Rounds a number up, also a negative number
            ce.RegisterFunction("CEILING.MATH", 1, 3, WithDefaults(AdaptLastTwoOptional(CeilingMath, 1, 0), 1, 1, 0), FunctionFlags.Scalar | FunctionFlags.Future | FunctionFlags.KeepsSingleValue);
            ce.RegisterFunction("COMBIN", 2, 2, Adapt(Combin), FunctionFlags.Scalar);
            ce.RegisterFunction("COMBINA", 2, 2, Adapt(CombinA), FunctionFlags.Scalar | FunctionFlags.Future);
            ce.RegisterFunction("COS", 1, 1, Adapt(Cos), FunctionFlags.Scalar);
            ce.RegisterFunction("COSH", 1, 1, Adapt(Cosh), FunctionFlags.Scalar);
            ce.RegisterFunction("COT", 1, 1, Adapt(Cot), FunctionFlags.Scalar | FunctionFlags.Future);
            ce.RegisterFunction("COTH", 1, 1, Adapt(Coth), FunctionFlags.Scalar | FunctionFlags.Future);
            ce.RegisterFunction("CSC", 1, 1, Adapt(Csc), FunctionFlags.Scalar | FunctionFlags.Future);
            ce.RegisterFunction("CSCH", 1, 1, Adapt(Csch), FunctionFlags.Scalar | FunctionFlags.Future);
            ce.RegisterFunction("DECIMAL", 2, 2, Adapt(Decimal), FunctionFlags.Scalar | FunctionFlags.Future);
            ce.RegisterFunction("DEGREES", 1, 1, Adapt(Degrees), FunctionFlags.Scalar);
            ce.RegisterFunction("ECMA.CEILING", 2, 2, Adapt(Ceiling), FunctionFlags.Scalar);
            ce.RegisterFunction("EVEN", 1, 1, Adapt(Even), FunctionFlags.Scalar);
            ce.RegisterFunction("EXP", 1, 1, Adapt(Exp), FunctionFlags.Scalar);
            ce.RegisterFunction("FACT", 1, 1, Adapt(Fact), FunctionFlags.Scalar);
            ce.RegisterFunction("FACTDOUBLE", 1, 1, AdaptWithoutLogical(1, static (_, x) => FactDouble(x[0])), FunctionFlags.Scalar);
            ce.RegisterFunction("FLOOR", 2, 2, Adapt(Floor), FunctionFlags.Scalar);
            ce.RegisterFunction("FLOOR.PRECISE", 1, 2, AdaptLastOptional(static (CalcContext _, double number, double significance) => FloorMath(number, significance, 0), 1), FunctionFlags.Scalar | FunctionFlags.Future); // Rounds a number down, also a negative number
            ce.RegisterFunction("FLOOR.MATH", 1, 3, WithDefaults(AdaptLastTwoOptional(FloorMath, 1, 0), 1, 1, 0), FunctionFlags.Scalar | FunctionFlags.Future | FunctionFlags.KeepsSingleValue);
            ce.RegisterFunction("GCD", 1, 255, WithoutLaterOmitted(Adapt(Gcd)), FunctionFlags.Range | FunctionFlags.KeepsSingleValue, AllowRange.All);
            ce.RegisterFunction("INT", 1, 1, Adapt(Int), FunctionFlags.Scalar);
            ce.RegisterFunction("ISO.CEILING", 1, 2, AdaptLastOptional(static (CalcContext _, double number, double significance) => CeilingMath(number, significance, 0), 1), FunctionFlags.Scalar);
            ce.RegisterFunction("LCM", 1, 255, WithoutLaterOmitted(Adapt(Lcm)), FunctionFlags.Range | FunctionFlags.KeepsSingleValue, AllowRange.All);
            ce.RegisterFunction("LN", 1, 1, Adapt(Ln), FunctionFlags.Scalar);
            ce.RegisterFunction("LOG", 1, 2, LogWithOptionalBase(Adapt(Log10), Adapt(Log)), FunctionFlags.Scalar);
            ce.RegisterFunction("LOG10", 1, 1, Adapt(Log10), FunctionFlags.Scalar);
            ce.RegisterFunction("MDETERM", 1, 1, Adapt(MDeterm), FunctionFlags.Range | FunctionFlags.ArrayParameters, AllowRange.All);
            ce.RegisterFunction("MINVERSE", 1, 1, Adapt(MInverse), FunctionFlags.Range | FunctionFlags.ReturnsArray | FunctionFlags.ArrayParameters, AllowRange.All);
            ce.RegisterFunction("MMULT", 2, 2, MMult, FunctionFlags.Range | FunctionFlags.ReturnsArray | FunctionFlags.ArrayParameters, AllowRange.All);
            ce.RegisterFunction("MOD", 2, 2, Adapt(Mod), FunctionFlags.Scalar);
            ce.RegisterFunction("MROUND", 2, 2, WithoutOmitted(AdaptWithoutLogical(MRound), 2), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue);
            ce.RegisterFunction("MULTINOMIAL", 1, 255, WithoutLaterOmitted(AdaptMultinomial(Multinomial)), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue, AllowRange.All);
            ce.RegisterFunction("MUNIT", 1, 1, MUnit, FunctionFlags.Scalar | FunctionFlags.ReturnsArray | FunctionFlags.Future); // Returns the unit matrix
            ce.RegisterFunction("ODD", 1, 1, Adapt(Odd), FunctionFlags.Scalar);
            ce.RegisterFunction("PERCENTOF", 2, 2, PercentOf, FunctionFlags.Range | FunctionFlags.Future, AllowRange.All);
            ce.RegisterFunction("PI", 0, 0, Adapt(Pi), FunctionFlags.Scalar);
            ce.RegisterFunction("POWER", 2, 2, Adapt(Power), FunctionFlags.Scalar);
            ce.RegisterFunction("PRODUCT", 1, 255, Product, FunctionFlags.Range, AllowRange.All);
            ce.RegisterFunction("QUOTIENT", 2, 2, WithoutOmitted(AdaptWithoutLogical(Quotient), 2), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue);
            ce.RegisterFunction("RADIANS", 1, 1, Adapt(Radians), FunctionFlags.Scalar);
            ce.RegisterFunction("RAND", 0, 0, Adapt(Rand), FunctionFlags.Scalar | FunctionFlags.Volatile);
            ce.RegisterFunction("RANDARRAY", 0, 5, RandArray, FunctionFlags.Scalar | FunctionFlags.ReturnsArray | FunctionFlags.KeepsSingleValue | FunctionFlags.Future | FunctionFlags.Volatile); // Returns an array of random numbers
            ce.RegisterFunction("RANDBETWEEN", 2, 2, WithoutOmitted(WithLastNumberFirst(AdaptWithoutLogical(RandBetween)), 2), FunctionFlags.Scalar | FunctionFlags.Volatile | FunctionFlags.KeepsSingleValue);
            ce.RegisterFunction("ROMAN", 1, 2, AdaptLastOptional(Roman, (ScalarValue)0), FunctionFlags.Scalar);
            ce.RegisterFunction("ROUND", 2, 2, Adapt(Round), FunctionFlags.Scalar);
            ce.RegisterFunction("ROUNDDOWN", 2, 2, Adapt(RoundDown), FunctionFlags.Scalar);
            ce.RegisterFunction("ROUNDUP", 2, 2, Adapt(RoundUp), FunctionFlags.Scalar);
            ce.RegisterFunction("SEC", 1, 1, Adapt(Sec), FunctionFlags.Scalar | FunctionFlags.Future);
            ce.RegisterFunction("SECH", 1, 1, Adapt(Sech), FunctionFlags.Scalar | FunctionFlags.Future);
            ce.RegisterFunction("SERIESSUM", 4, 4, WithoutOmitted(AdaptSeriesSum(SeriesSum), 4), FunctionFlags.Range | FunctionFlags.KeepsSingleValue, AllowRange.Only, 3);
            ce.RegisterFunction("SIGN", 1, 1, Adapt(Sign), FunctionFlags.Scalar);
            ce.RegisterFunction("SIN", 1, 1, Adapt(Sin), FunctionFlags.Scalar);
            ce.RegisterFunction("SINH", 1, 1, Adapt(Sinh), FunctionFlags.Scalar);
            ce.RegisterFunction("SQRT", 1, 1, Adapt(Sqrt), FunctionFlags.Scalar);
            ce.RegisterFunction("SQRTPI", 1, 1, AdaptWithoutLogical(1, static (_, x) => SqrtPi(x[0])), FunctionFlags.Scalar);
            ce.RegisterFunction("SUBTOTAL", 2, 255, Adapt(Subtotal), FunctionFlags.Range | FunctionFlags.KeepsSingleValue, AllowRange.Except, 0);
            ce.RegisterFunction("SUM", 1, 255, Sum, FunctionFlags.Range, AllowRange.All);
            ce.RegisterFunction("SUMIF", 2, 3, AdaptLastOptional(SumIf), FunctionFlags.Range, AllowRange.Only, 0, 2);
            ce.RegisterFunction("SUMIFS", 3, 255, AdaptIfs(SumIfs), FunctionFlags.Range, AllowRange.Only, new[] { 0 }.Concat(Enumerable.Range(0, 128).Select(x => x * 2 + 1)).ToArray());
            ce.RegisterFunction("SUMPRODUCT", 1, 255, Adapt(SumProduct), FunctionFlags.Range | FunctionFlags.ArrayParameters, AllowRange.All);
            ce.RegisterFunction("SUMSQ", 1, 255, SumSq, FunctionFlags.Range, AllowRange.All);
            ce.RegisterFunction("SUMX2MY2", 2, 2, Adapt(SumX2MY2), FunctionFlags.Range | FunctionFlags.ArrayParameters, AllowRange.All);
            ce.RegisterFunction("SUMX2PY2", 2, 2, Adapt(SumX2PY2), FunctionFlags.Range | FunctionFlags.ArrayParameters, AllowRange.All);
            ce.RegisterFunction("SUMXMY2", 2, 2, Adapt(SumXMY2), FunctionFlags.Range | FunctionFlags.ArrayParameters, AllowRange.All);
            ce.RegisterFunction("TAN", 1, 1, Adapt(Tan), FunctionFlags.Scalar);
            ce.RegisterFunction("TANH", 1, 1, Adapt(Tanh), FunctionFlags.Scalar);
            ce.RegisterFunction("TRUNC", 1, 2, AdaptLastOptional(Trunc, 0), FunctionFlags.Scalar);

            ce.RefuseRanges(
                "FACTDOUBLE", "GCD", "LCM", "MROUND", "MULTINOMIAL", "QUOTIENT", "RANDBETWEEN", "SERIESSUM",
                "SQRTPI");
            ce.RefuseSheetRanges(XLError.IncompatibleValue, "SUBTOTAL");
            ce.RefuseExternalReferences("SUMIF", "SUMIFS");
        }

        #endregion Register

        public static double ASinh(double x)
        {
            return Math.Log(x + Math.Sqrt(x * x + 1.0));
        }

        public static double DegreesToGrads(double degrees)
        {
            return degrees / 9.0 * 10.0;
        }

        public static double DegreesToRadians(double degrees)
        {
            return Math.PI / 180.0 * degrees;
        }

        public static double GradsToDegrees(double grads)
        {
            return grads / 10.0 * 9.0;
        }

        public static double GradsToRadians(double grads)
        {
            return grads / 200.0 * Math.PI;
        }

        public static double RadiansToDegrees(double radians)
        {
            return 180.0 / Math.PI * radians;
        }

        public static double RadiansToGrads(double radians)
        {
            return radians / Math.PI * 200.0;
        }

        /// <summary>
        /// Get the result of a function that can be too large for a number.
        /// </summary>
        private static ScalarValue ToFinite(double number) => double.IsFinite(number) ? number : XLError.NumberInvalid;

        /// <summary>
        /// Get a reciprocal. It is 0 for a number that is infinite or nearly infinite.
        /// </summary>
        private static double GetReciprocal(double number) => XLMath.ToZeroIfSubnormal(RegisterMath.Divide(1, number)) + 0.0;

        private static ScalarValue Abs(double number)
        {
            return Math.Abs(number);
        }

        private static ScalarValue Acos(double number)
        {
            if (Math.Abs(number) > 1)
                return XLError.NumberInvalid;

            return ElementaryMath.Acos(number);
        }

        private static ScalarValue Acosh(double number)
        {
            if (number < 1)
                return XLError.NumberInvalid;

            return ToFinite(ElementaryMath.Acosh(number));
        }

        private static ScalarValue Acot(double angle)
        {
            return ElementaryMath.Acot(angle);
        }

        private static ScalarValue Acoth(double angle)
        {
            if (Math.Abs(angle) <= 1)
                return XLError.NumberInvalid;

            return ElementaryMath.Acoth(angle);
        }

        private static ScalarValue Arabic(CalcContext ctx, string input)
        {
            if (input.Length > 255)
                return XLError.IncompatibleValue;

            // Check minus sign
            var text = input.AsSpan().Trim();
            var minusSign = text.Length > 0 && text[0] == '-';
            if (minusSign)
                text = text[1..];

            var total = 0;
            for (var i = text.Length - 1; i >= 0; --i)
            {
                var addSymbol = char.ToUpperInvariant(text[i]);
                if (!RomanSymbolValues.TryGetValue(addSymbol, out var addValue))
                    return XLError.IncompatibleValue;

                total += addValue;

                // Standard roman numbers allow only one subtract symbol, Excel allows many
                // subtract symbols of different types.
                while (i > 0)
                {
                    var subtractSymbol = char.ToUpperInvariant(text[i - 1]);
                    if (!RomanSymbolValues.TryGetValue(subtractSymbol, out var subtractValue))
                        return XLError.IncompatibleValue;

                    if (subtractValue >= addValue)
                        break;

                    total -= subtractValue;
                    --i;
                }
            }

            if (minusSign && total == 0)
                return XLError.NumberInvalid;

            return minusSign ? -total : total;
        }

        private static ScalarValue Asin(double number)
        {
            if (Math.Abs(number) > 1)
                return XLError.NumberInvalid;

            return XLMath.ToZeroIfSubnormal(ElementaryMath.Asin(number));
        }

        private static ScalarValue Asinh(double number)
        {
            return ToFinite(ElementaryMath.Asinh(number));
        }

        private static ScalarValue Atan(double number)
        {
            return ElementaryMath.Atan(number);
        }

        private static ScalarValue Atan2(CalcContext ctx, double x, double y)
        {
            if (x == 0 && y == 0)
                return XLError.DivisionByZero;

            return ToFinite(ElementaryMath.Atan2(y, x));
        }

        private static ScalarValue Atanh(double number)
        {
            if (Math.Abs(number) >= 1)
                return XLError.NumberInvalid;

            return ElementaryMath.Atanh(number);
        }

        private static ScalarValue Base(CalcContext ctx, double number, double radix, double minLength)
        {
            // A negative number is an error also above -1.
            if (number < 0)
                return XLError.NumberInvalid;

            number = Math.Truncate(number);
            radix = Math.Truncate(radix);
            minLength = Math.Truncate(minLength);
            if (number is < 0 or > MaxDoubleInt || radix is < 2 or > 36 || minLength is < 0 or > 255)
                return XLError.NumberInvalid;

            var sb = new StringBuilder();
            while (number > 0)
            {
                ctx.ThrowIfCancelled();
                var digit = (int)(number % radix);
                number = Math.Floor(number / radix);

                var digitChar = digit < 10
                    ? (char)(digit + '0')
                    : (char)(digit - 10 + 'A');
                sb.Insert(0, digitChar);
            }

            return sb.ToString().PadLeft((int)minLength, '0');
        }

        private static ScalarValue Ceiling(CalcContext ctx, double number, double significance)
        {
            if (significance == 0)
                return 0;

            if (significance < 0 && number > 0)
                return XLError.NumberInvalid;

            return MultiplySteps(Math.Ceiling(CountSteps(number, significance)), significance);
        }

        private static ScalarValue CeilingMath(double number, double significance, double mode)
        {
            if (number == 0 || significance == 0)
                return 0;

            if (double.IsSubnormal(significance))
                return XLError.DivisionByZero;

            significance = Math.Abs(significance);
            var quotient = CountSteps(number, significance);

            // Mode 1 very similar to behavior of CEILING function, i.e. ceil
            // away from zero even for negative numbers. Mode 1 is not the same
            // as CEILING, e.g. CEILING(-5.5, 2.1) vs CEILING.MATH(-5.5, 2.1, 1)).
            if (number < 0 && mode != 0)
                return MultiplySteps(Math.Floor(quotient), significance);

            return MultiplySteps(Math.Ceiling(quotient), significance);
        }

        private static ScalarValue Combin(CalcContext ctx, double number, double numberChosen)
        {
            if (number < 0 || numberChosen < 0)
                return XLError.NumberInvalid;

            var n = Math.Truncate(number);
            var k = Math.Truncate(numberChosen);
            return n >= int.MaxValue || k > n ? XLError.NumberInvalid : ToFinite(XLMath.Combin(ctx, n, k));
        }

        private static ScalarValue CombinA(CalcContext ctx, double number, double chosen)
        {
            var n = Math.Truncate(number);
            var k = Math.Truncate(chosen);
            if (n == 0 && k == 0)
                return 1;

            if (n < 0 || chosen < 0)
                return XLError.NumberInvalid;

            var total = n + k - 1;
            return total >= int.MaxValue || k > total ? XLError.NumberInvalid : ToFinite(XLMath.Combin(ctx, total, k));
        }

        private static ScalarValue Cos(double number)
        {
            if (Math.Abs(number) >= MaxAngle)
                return XLError.NumberInvalid;

            return CircularMath.Cos(number);
        }

        private static ScalarValue Cosh(double number)
        {
            return ToFinite(ElementaryMath.Cosh(number));
        }

        private static ScalarValue Cot(double angle)
        {
            if (Math.Abs(angle) >= MaxAngle)
                return XLError.NumberInvalid;

            var tan = CircularMath.Tan(angle);
            if (tan == 0)
                return XLError.DivisionByZero;

            return RegisterMath.Divide(1, tan);
        }

        private static ScalarValue Coth(double angle)
        {
            var tanh = XLMath.ToZeroIfSubnormal(ElementaryMath.Tanh(angle));
            if (tanh == 0)
                return XLError.DivisionByZero;

            return RegisterMath.Divide(1, tanh);
        }

        private static ScalarValue Csc(double angle)
        {
            if (angle == 0)
                return XLError.DivisionByZero;

            if (Math.Abs(angle) >= MaxAngle)
                return XLError.NumberInvalid;

            return RegisterMath.Divide(1, CircularMath.Sin(angle));
        }

        private static ScalarValue Csch(double angle)
        {
            var sinh = ElementaryMath.Sinh(angle);
            if (sinh == 0)
                return XLError.DivisionByZero;

            return GetReciprocal(sinh);
        }

        private static ScalarValue Decimal(CalcContext ctx, string text, double radix)
        {
            radix = Math.Truncate(radix);
            if (radix is < 2 or > 36)
                return XLError.NumberInvalid;

            if (text.Length > 255)
                return XLError.IncompatibleValue;

            // The function accepts the prefix of a hexadecimal number.
            var digits = text.AsSpan().TrimStart();
            if (radix == 16 && digits.StartsWith("0x", StringComparison.OrdinalIgnoreCase))
                digits = digits[2..];

            var result = 0d;
            foreach (var digit in digits)
            {
                ctx.ThrowIfCancelled();
                var digitNumber = digit switch
                {
                    >= '0' and <= '9' => digit - '0',
                    >= 'A' and <= 'Z' => digit - 'A' + 10,
                    >= 'a' and <= 'z' => digit - 'a' + 10,
                    _ => int.MaxValue,
                };

                if (digitNumber > radix - 1)
                    return XLError.NumberInvalid;

                result = result * radix + digitNumber;

                if (double.IsInfinity(result))
                    return XLError.NumberInvalid;
            }

            return result;
        }

        private static ScalarValue Degrees(double number)
        {
            return RegisterMath.Multiply(number, 180.0 / Math.PI);
        }

        private static ScalarValue Even(double number)
        {
            // Round away from zero for both signs.
            var num = Math.Ceiling(Math.Abs(number));
            if (!XLMath.IsEven(num))
                num++;

            return number < 0 ? -num : num;
        }

        private static ScalarValue Exp(double number)
        {
            return ToFinite(RegisterMath.Exp(number));
        }

        private static ScalarValue Fact(double n)
        {
            if (n < 0)
                return XLError.NumberInvalid;

            n = XLMath.ToWholeNumber(n);
            return n >= 171 ? XLError.NumberInvalid : XLMath.Factorial((int)n);
        }

        private static ScalarValue FactDouble(double n)
        {
            if (n < -1)
                return XLError.NumberInvalid;

            // Excel multiplies from the largest number to the smallest one. A different order changes the last digit.
            var result = 1d;
            for (var i = Math.Truncate(n); i > 1 && double.IsFinite(result); i -= 2)
                result *= i;

            return ToFinite(result);
        }

        /// <summary>
        /// Get the number of steps in a number for <c>CEILING</c> and <c>FLOOR</c>. Excel uses 15 significant digits of the
        /// quotient, so <c>0.3/0.1</c> is 3 and not 2.9999999999999996.
        /// </summary>
        private static double CountSteps(double number, double step)
        {
            return XLMath.RoundTo15Digits(XLMath.ToZeroIfSubnormal(RegisterMath.Divide(number, step)));
        }

        /// <remarks>The addition changes a negative zero to a zero.</remarks>
        private static double MultiplySteps(double count, double step) => RegisterMath.Multiply(count, step) + 0.0;

        private static ScalarValue Floor(CalcContext ctx, double number, double significance)
        {
            // Rounding down, to zero. If we are at the zero, there is nowhere to go.
            if (number == 0)
                return 0;

            if (number > 0 && significance < 0)
                return XLError.NumberInvalid;

            if (significance == 0)
                return XLError.DivisionByZero;

            return MultiplySteps(Math.Floor(CountSteps(number, significance)), significance);
        }

        private static ScalarValue FloorMath(double number, double significance, double mode)
        {
            if (significance == 0)
                return 0d;

            if (double.IsSubnormal(significance))
                return XLError.DivisionByZero;

            significance = Math.Abs(significance);
            var quotient = CountSteps(number, significance);

            // Mode 0 floors numbers to lower number.
            if (number >= 0 || mode == 0)
                return MultiplySteps(Math.Floor(quotient), significance);

            // Mode !0 truncates negative number, i.e. closer to zero
            return MultiplySteps(Math.Truncate(quotient), significance);
        }

        /// <summary>
        /// Remove the arguments that are one blank cell. <c>GCD</c> and <c>LCM</c> ignore them, but not the blank cells of a
        /// larger area.
        /// </summary>
        /// <returns><c>false</c> when there is no other argument.</returns>
        private static bool TryRemoveBlankCells(List<Array> arrays)
        {
            arrays.RemoveAll(static array => array.Width == 1 && array.Height == 1 && array[0, 0].IsBlank);
            return arrays.Count > 0;
        }

        private static ScalarValue Gcd(CalcContext ctx, List<Array> arrays)
        {
            if (!TryRemoveBlankCells(arrays))
                return XLError.IncompatibleValue;

            var result = 0d;
            var isValid = true;
            foreach (var array in arrays)
            {
                foreach (var scalar in array)
                {
                    ctx.ThrowIfCancelled();
                    if (scalar.IsLogical)
                        return XLError.IncompatibleValue;

                    if (!scalar.ToNumber(ctx).TryPickT0(out var number, out var error))
                        return error;

                    // The error of a later argument has priority over the size of the numbers.
                    isValid &= number is >= 0 and <= MaxDivisorNumber;
                    if (isValid)
                        result = Gcd(number, Math.Truncate(result));
                }
            }

            return isValid ? result : XLError.NumberInvalid;
        }

        private static double Gcd(double a, double b)
        {
            a = Math.Truncate(a);
            b = Math.Truncate(b);
            while (b != 0)
                (a, b) = (b, a % b);

            return a;
        }

        private static OneOf<double[,], XLError> GetArray(AnyValue value, CalcContext ctx)
        {
            if (value.TryPickSingleOrMultiValue(out var scalar, out var array, ctx))
                array = new ScalarArray(scalar, 1, 1);

            var rows = array.Height;
            var cols = array.Width;
            var arr = ctx.AllocateArray<double>(rows, cols);

            for (var row = 0; row < rows; row++)
            {
                ctx.ThrowIfCancelled();
                for (var col = 0; col < cols; col++)
                {
                    if (!array[row, col].TryPickNumber(out var number, out var error))
                        return error;

                    arr[row, col] = number;
                }
            }

            return arr;
        }

        private static ScalarValue Int(double number)
        {
            var whole = Math.Truncate(number);
            if (number == whole)
                return number;

            // A very small negative number is zero, as in SIGN.
            if (XLMath.IsZeroAsLogical(Math.Abs(number)))
                return 0;

            // Excel uses 15 significant digits of a number below 1E15, so INT(3-2^-51) is 3.
            const double maxNumber = 1e15;
            if (Math.Abs(number) < maxNumber)
                return Math.Floor(XLMath.RoundTo15Digits(number));

            // The subtraction can round, e.g. INT(-(2^50-0.125)) is -1125899906842625.
            return number < whole ? Math.Truncate(number - 1) : whole;
        }

        private static ScalarValue Lcm(CalcContext ctx, List<Array> arrays)
        {
            if (!TryRemoveBlankCells(arrays))
                return XLError.IncompatibleValue;

            var numbers = new List<double>();
            var isValid = true;
            foreach (var array in arrays)
            {
                foreach (var scalar in array)
                {
                    ctx.ThrowIfCancelled();
                    if (scalar.IsLogical)
                        return XLError.IncompatibleValue;

                    if (!scalar.ToNumber(ctx).TryPickT0(out var number, out var error))
                        return error;

                    // The error of a later argument has priority over the size of the numbers.
                    isValid &= number is >= 0 and <= MaxDivisorNumber;
                    numbers.Add(Math.Truncate(number));
                }
            }

            if (!isValid)
                return XLError.NumberInvalid;

            // The result is 0 also after a multiple that is too large.
            if (numbers.Contains(0))
                return 0;

            // Excel starts with the last number. The order changes the result only if a multiple is approximately 2^53.
            var result = 1d;
            for (var i = numbers.Count - 1; i >= 0; i--)
            {
                ctx.ThrowIfCancelled();
                result = Lcm(result, numbers[i]);
                if (result > MaxDivisorNumber)
                    return XLError.NumberInvalid;
            }

            return result;
        }

        private static double Lcm(double a, double b)
        {
            if (a == 0 || b == 0) return 0;
            return a * (b / Gcd(a, b));
        }

        private static ScalarValue Ln(double x)
        {
            if (x <= 0)
                return XLError.NumberInvalid;

            return ElementaryMath.Log(x);
        }

        private static ScalarValue Log(CalcContext ctx, double x, double @base)
        {
            if (x <= 0 || @base <= 0)
                return XLError.NumberInvalid;

            if (@base == 1)
                return XLError.DivisionByZero;

            // Excel does not correct the quotient, so LOG(1000,10) is 2.9999999999999996. The sum changes a negative zero.
            return RegisterMath.Divide(ElementaryMath.Log(x), ElementaryMath.Log(@base)) + 0.0;
        }

        /// <summary>
        /// Excel uses the function <c>LOG10</c> if there is no base. The result for the base 10 can have a different last digit.
        /// </summary>
        private static CalcEngineFunction LogWithOptionalBase(CalcEngineFunction log10, CalcEngineFunction log)
        {
            return (ctx, args) => args.Length == 1 ? log10(ctx, args) : log(ctx, args);
        }

        private static ScalarValue Log10(double x)
        {
            if (x <= 0)
                return XLError.NumberInvalid;

            return ElementaryMath.Log10(x);
        }

        private static AnyValue MDeterm(CalcContext ctx, AnyValue value)
        {
            if (!GetArray(value, ctx).TryPickT0(out var array, out var error))
                return error;

            var isSquare = array.GetLength(0) == array.GetLength(1);
            if (!isSquare)
                return XLError.IncompatibleValue;

            return ToFinite(MatrixFactorization.GetDeterminant(array, ctx)).ToAnyValue();
        }

        private static AnyValue MInverse(CalcContext ctx, AnyValue value)
        {
            if (!GetArray(value, ctx).TryPickT0(out var array, out var error))
                return error;

            var isSquare = array.GetLength(0) == array.GetLength(1);
            if (!isSquare)
                return XLError.IncompatibleValue;

            var inverse = MatrixFactorization.GetInverse(array, ctx);
            if (inverse is null)
                return XLError.NumberInvalid;

            return new NumberArray(inverse);
        }

        private static AnyValue MMult(CalcContext ctx, Span<AnyValue> args)
        {
            if (!GetArray(args[0], ctx).TryPickT0(out var matrixA, out var errorA))
                return errorA;

            if (!GetArray(args[1], ctx).TryPickT0(out var matrixB, out var errorB))
                return errorB;

            if (matrixA.GetLength(1) != matrixB.GetLength(0))
                return XLError.IncompatibleValue;

            var matrixC = ctx.AllocateArray<double>(matrixA.GetLength(0), matrixB.GetLength(1));
            for (var i = 0; i < matrixA.GetLength(0); i++)
            {
                for (var j = 0; j < matrixB.GetLength(1); j++)
                {
                    ctx.ThrowIfCancelled();
                    var sum = MatrixFactorization.Multiply(matrixA[i, 0], matrixB[0, j]);
                    for (var k = 1; k < matrixA.GetLength(1); k++)
                    {
                        ctx.ThrowIfCancelled();
                        sum = RegisterMath.Add(sum, MatrixFactorization.Multiply(matrixA[i, k], matrixB[k, j]));
                    }

                    if (!double.IsFinite(sum))
                        return XLError.NumberInvalid;

                    // The sum changes a negative zero to zero.
                    matrixC[i, j] = sum + 0.0;
                }
            }

            return new NumberArray(matrixC);
        }

        private static ScalarValue Mod(CalcContext ctx, double number, double divisor)
        {
            // Excel has no result for a quotient that is this large.
            const double maxQuotient = 1125900000000;

            if (divisor == 0 || !double.IsFinite(divisor))
                return XLError.DivisionByZero;

            // A calculation can give a divisor that is less than the smallest normal number.
            if (double.IsSubnormal(divisor))
            {
                if (XLMath.IsZeroAsLogical(divisor))
                    return XLError.DivisionByZero;

                return number == 0 ? 0d : XLError.NumberInvalid;
            }

            var quotient = RegisterMath.Divide(number, divisor);
            if (Math.Abs(quotient) >= maxQuotient)
                return XLError.NumberInvalid;

            // The operator has the exact remainder with the sign of the number. The result has the sign of the divisor.
            var remainder = number % divisor;
            if (remainder != 0 && remainder < 0 != divisor < 0)
            {
                if (double.IsSubnormal(remainder))
                {
                    // Excel splits the divisor in two parts to calculate the remainder. It has no result if a part is too small.
                    const double maxSubnormalQuotient = 1 << 26;
                    if (Math.Abs(quotient) >= maxSubnormalQuotient || double.IsSubnormal(GetLowerPart(divisor)))
                        return XLError.NumberInvalid;

                    // Excel does not change the sign of a very small number.
                    if (XLMath.IsZeroAsLogical(Math.Abs(remainder)))
                        remainder = -remainder;
                }

                remainder = RegisterMath.Add(remainder, divisor);
                if (remainder == divisor)
                    return 0;
            }

            return double.IsSubnormal(remainder) ? XLError.NumberInvalid : remainder + 0.0;
        }

        /// <summary>
        /// Get the part of a number that is not in its first 26 bits.
        /// </summary>
        private static double GetLowerPart(double number)
        {
            const double factor = (1 << 27) + 1;
            var product = factor * number;
            return number - (product - (product - number));
        }

        private static ScalarValue MRound(CalcContext ctx, double number, double multiple)
        {
            if (multiple == 0)
                return 0;

            if (number == 0)
                return 0;

            if (Math.Sign(number) != Math.Sign(multiple))
                return XLError.NumberInvalid;

            // The quotient of two decimal numbers has a small error, e.g. 0.145/0.01 is 14.499999999999998. The largest
            // difference to a half that Excel still rounds up is between 90 and 91 parts of 2^54.
            const double maxDifference = 5e-15;
            var quotient = RegisterMath.Divide(number, multiple);
            var lower = Math.Floor(quotient);
            var count = 0.5 - (quotient - lower) <= maxDifference ? lower + 1 : lower;

            // The sum changes a negative zero to zero. The product is infinite if the quotient is infinite.
            return ToFinite(RegisterMath.Multiply(count, multiple) + 0.0);
        }

        private static AnyValue MUnit(CalcContext ctx, Span<AnyValue> args)
        {
            if (!ToNumber(args[0], ctx).TryPickT0(out var dimension, out var error))
                return error;

            dimension = XLMath.ToWholeNumber(dimension);
            if (dimension < 1 || !ArrayShape.IsValidSize(dimension, dimension))
                return XLError.IncompatibleValue;

            return new UnitMatrix((int)dimension);
        }

        private static ScalarValue Multinomial(CalcContext ctx, List<IEnumerable<ScalarValue>> numberCollections)
        {
            // Excel has no factorial of a larger number.
            const double maxSum = 170;
            var numbers = new List<double>();
            var sum = 0.0;
            foreach (var numberCollection in numberCollections)
            {
                foreach (var scalar in numberCollection)
                {
                    ctx.ThrowIfCancelled();
                    if (scalar.IsLogical)
                        return XLError.IncompatibleValue;

                    if (!scalar.ToNumber(ctx).TryPickT0(out var number, out var error))
                        return error;

                    // The error of a later argument has priority over the size of the numbers.
                    numbers.Add(number < 0 ? double.PositiveInfinity : Math.Truncate(number));
                    sum += numbers[^1];
                }
            }

            if (sum > maxSum)
                return XLError.NumberInvalid;

            // Excel adds the logarithms of the factors, so MULTINOMIAL(2,3) is 9.999999999999998.
            var logarithm = 0.0;
            for (var i = 2; i <= sum; i++)
                logarithm += ElementaryMath.Log10(i);

            for (var item = numbers.Count - 1; item >= 0; item--)
            {
                for (var i = 2; i <= numbers[item]; i++)
                    logarithm -= ElementaryMath.Log10(i);
            }

            return XLMath.Pow(10, logarithm).Match<ScalarValue>(static power => power, static error => error);
        }

        private static ScalarValue Odd(double number)
        {
            // Round away from zero for both signs.
            var num = Math.Ceiling(Math.Abs(number));
            if (!XLMath.IsOdd(num))
                num++;

            return number < 0 ? -num : num;
        }

        private static ScalarValue Pi()
        {
            return Math.PI;
        }

        private static ScalarValue Power(CalcContext ctx, double x, double y)
        {
            return XLMath.Power(x, y).Match<ScalarValue>(static power => power, static error => error);
        }

        private static AnyValue Product(CalcContext ctx, Span<AnyValue> args)
        {
            return Product(ctx, args, TallyNumbers.WithoutScalarBlank);
        }

        internal static AnyValue Product(CalcContext ctx, Span<AnyValue> args, ITally tally)
        {
            var result = tally.Tally(ctx, args, new ProductState(1, false));
            if (!result.TryPickT0(out var state, out var error))
                return error;

            return state.HasValues ? state.Product : 0;
        }

        private static ScalarValue Quotient(CalcContext ctx, double dividend, double divisor)
        {
            if (divisor == 0)
                return XLError.DivisionByZero;

            // Excel refuses a divisor below the smallest normal number, also for a dividend of zero.
            return double.IsNormal(divisor) ? Math.Truncate(RegisterMath.Divide(dividend, divisor)) + 0.0 : XLError.NumberInvalid;
        }

        private static ScalarValue Radians(double angle)
        {
            // Excel multiplies by one factor. A different order of the operations changes the last digit.
            return XLMath.ToZeroIfSubnormal(RegisterMath.Multiply(angle, Math.PI / 180.0));
        }

        private static ScalarValue Rand()
        {
            return _rnd.NextDouble();
        }

        private static ScalarValue RandBetween(CalcContext ctx, double lowerBound, double upperBound)
        {
            if (lowerBound > upperBound)
                return XLError.NumberInvalid;

            // Excel does not round a very small number up to 1. The sum changes a negative zero to zero.
            var lower = XLMath.IsZeroAsLogical(lowerBound) ? 0 : Math.Ceiling(lowerBound) + 0.0;
            var upper = Math.Max(Math.Floor(upperBound), lower);
            return double.IsFinite(upper - lower + 1) ? GetRandomWholeNumber(lower, upper) : XLError.NumberInvalid;
        }

        private static double GetRandomWholeNumber(double lowerBound, double upperBound)
        {
            var random = _rnd.NextDouble();
            var count = upperBound - lowerBound + 1;
            if (!double.IsFinite(count))
                return Math.Round(Interpolate(lowerBound, upperBound, random));

            // Each whole number has the same probability. The sum of large numbers can round up past the limit.
            return Math.Min(lowerBound + Math.Floor(random * count), upperBound);
        }

        /// <summary>
        /// Get a number between two numbers. Their difference can be infinite. The sum can round past a limit.
        /// </summary>
        private static double Interpolate(double lowerBound, double upperBound, double fraction)
        {
            return Math.Clamp(lowerBound * (1 - fraction) + upperBound * fraction, lowerBound, upperBound);
        }

        private static AnyValue RandArray(CalcContext ctx, Span<AnyValue> args)
        {
            if (!DynamicArrays.TryGetNumber(args, 0, 1, ctx, out var rows, out var error) ||
                !DynamicArrays.TryGetNumber(args, 1, 1, ctx, out var columns, out error) ||
                !DynamicArrays.TryGetNumber(args, 2, 0, ctx, out var min, out error) ||
                !DynamicArrays.TryGetNumber(args, 3, 1, ctx, out var max, out error) ||
                !DynamicArrays.TryGetLogical(args, 4, ctx, out var isWhole, out error))
                return error;

            rows = XLMath.ToWholeNumber(rows);
            columns = XLMath.ToWholeNumber(columns);
            if (rows < 0 || columns < 0 || min > max)
                return XLError.IncompatibleValue;

            // Excel has no empty array.
            if (rows == 0 || columns == 0)
                return XLError.Calculation;

            // Excel accepts only whole limits for whole numbers.
            if (!ArrayShape.IsValidSize(rows, columns) || (isWhole && (min != Math.Floor(min) || max != Math.Floor(max))))
                return XLError.IncompatibleValue;

            var numbers = ctx.AllocateArray<double>((int)rows, (int)columns);
            for (var row = 0; row < rows; ++row)
            {
                ctx.ThrowIfCancelled();
                for (var column = 0; column < columns; ++column)
                    numbers[row, column] = isWhole ? GetRandomWholeNumber(min, max) : Interpolate(min, max, _rnd.NextDouble());
            }

            return new NumberArray(numbers);
        }

        private static ScalarValue Roman(CalcContext ctx, ScalarValue numberValue, ScalarValue formValue)
        {
            if (!numberValue.ToNumber(ctx).TryPickT0(out var number, out var numberError))
                return numberError;

            // TRUE is the classic form 0 and FALSE is the simplified form 4.
            var formNumber = formValue.TryPickLogical(out var isClassic) ? (isClassic ? 0 : 4) : formValue;
            if (!formNumber.ToNumber(ctx).TryPickT0(out var formOrError, out var formError))
                return formError;

            if (number == 0)
                return string.Empty;

            if (number is < 0 or > 3999)
                return XLError.IncompatibleValue;

            var form = (int)Math.Truncate(formOrError);
            if (form is < 0 or > 4)
                return XLError.IncompatibleValue;

            // The result can have at most 15 chars
            var result = new StringBuilder(15);
            var subtractValues = RomanForms.Value[form];
            foreach (var subtract in subtractValues)
            {
                // While the number is larger than the current value, append the symbol
                while (number >= subtract.Value)
                {
                    result.Append(subtract.Symbol);
                    number -= subtract.Value;
                }
            }

            return result.ToString();
        }

        private static ScalarValue Round(CalcContext ctx, double value, double digits)
        {
            return XLMath.Round(value, digits);
        }

        private static ScalarValue RoundDown(CalcContext ctx, double value, double digits)
        {
            return XLMath.RoundDown(value, digits);
        }

        private static ScalarValue RoundUp(CalcContext ctx, double value, double digits)
        {
            return XLMath.RoundUp(value, digits).Match<ScalarValue>(static x => x, static x => x);
        }

        private static ScalarValue Sec(double angle)
        {
            if (Math.Abs(angle) >= MaxAngle)
                return XLError.NumberInvalid;

            // Cos is actually never 0, because PI/2 can't be represented
            // as a double. It's just a really small number and the result
            // is thus never infinity.
            return RegisterMath.Divide(1, CircularMath.Cos(angle));
        }

        private static ScalarValue Sech(double angle)
        {
            return GetReciprocal(ElementaryMath.Cosh(angle));
        }

        private static ScalarValue SeriesSum(CalcContext ctx, double input, double initial, double step, Array coefficients)
        {
            var total = 0d;
            var exponent = initial;
            foreach (var coefScalar in coefficients)
            {
                ctx.ThrowIfCancelled();

                // Excel skips a blank cell. The next coefficient uses its power.
                if (coefScalar.IsBlank)
                    continue;

                if (!coefScalar.TryPickNumber(out var coef, out var error))
                    return error;

                if (!double.IsFinite(exponent))
                    return XLError.NumberInvalid;

                // Excel ignores the root of a negative number, also the cube root that POWER has.
                if (input >= 0 || exponent == Math.Truncate(exponent))
                {
                    if (!XLMath.Pow(input, exponent).TryPickT0(out var power, out _))
                        return XLError.NumberInvalid;

                    total = RegisterMath.Add(total, XLMath.ToZeroIfSubnormal(RegisterMath.Multiply(coef, power)));
                    if (!double.IsFinite(total))
                        return XLError.NumberInvalid;
                }

                exponent = RegisterMath.Add(exponent, step);
            }

            return total;
        }

        private static ScalarValue Sign(double number)
        {
            return XLMath.IsZeroAsLogical(number) ? 0 : Math.Sign(number);
        }

        private static ScalarValue Sin(double radians)
        {
            if (Math.Abs(radians) >= MaxAngle)
                return XLError.NumberInvalid;

            return CircularMath.Sin(radians);
        }

        private static ScalarValue Sinh(double number)
        {
            return ToFinite(ElementaryMath.Sinh(number));
        }

        private static ScalarValue Sqrt(double number)
        {
            if (number < 0)
                return XLError.NumberInvalid;

            return RegisterMath.Sqrt(number);
        }

        private static ScalarValue SqrtPi(double number)
        {
            if (number < 0)
                return XLError.NumberInvalid;

            return ToFinite(RegisterMath.Sqrt(XLMath.ToZeroIfSubnormal(RegisterMath.Multiply(number, Math.PI))));
        }

        /// <summary>
        /// Get the error of the arguments of a function that accepts only references. An argument that is an error has
        /// priority over an earlier argument that is not a reference. A 3D reference is not valid.
        /// </summary>
        private static XLError? GetReferenceError(Span<AnyValue> args)
        {
            if (GetErrorValue(args) is { } error)
                return error;

            foreach (var arg in args)
            {
                if (!arg.TryPickReference(out var reference, out _) || reference.IsThreeDimensional)
                    return XLError.IncompatibleValue;
            }

            return null;
        }

        /// <summary>
        /// Get the first argument that is an error. A cell with an error is not such an argument.
        /// </summary>
        private static XLError? GetErrorValue(Span<AnyValue> args)
        {
            foreach (var arg in args)
            {
                if (arg.TryPickError(out var error))
                    return error;
            }

            return null;
        }

        private static AnyValue Subtotal(CalcContext ctx, double number, AnyValue[] fnArgs)
        {
            // A count skips the error in a cell, but not an argument that is an error, e.g. a refused range of sheets. This
            // error has priority over an unknown function number.
            var args = fnArgs.AsSpan();
            if (GetReferenceError(args) is { } error)
                return error;

            var funcNumber = number switch
            {
                >= 1 and < 12 => (int)number,
                >= 101 and < 112 => (int)number,
                _ => -1,
            };

            if (funcNumber < 0)
                return XLError.IncompatibleValue;

            return funcNumber switch
            {
                1 => Statistical.Average(ctx, args, TallyNumbers.Subtotal10),
                2 => Statistical.Count(ctx, args, TallyNumbers.Subtotal10Count),
                3 => Statistical.Count(ctx, args, TallyAll.Subtotal10),
                4 => Statistical.Max(ctx, args, TallyNumbers.Subtotal10),
                5 => Statistical.Min(ctx, args, TallyNumbers.Subtotal10),
                6 => Product(ctx, args, TallyNumbers.Subtotal10),
                7 => Statistical.StDev(ctx, args, TallyNumbers.Subtotal10),
                8 => Statistical.StDevP(ctx, args, TallyNumbers.Subtotal10),
                9 => Sum(ctx, args, TallyNumbers.Subtotal10),
                10 => Statistical.Var(ctx, args, TallyNumbers.Subtotal10),
                11 => Statistical.VarP(ctx, args, TallyNumbers.Subtotal10),
                101 => Statistical.Average(ctx, args, TallyNumbers.Subtotal100),
                102 => Statistical.Count(ctx, args, TallyNumbers.Subtotal100Count),
                103 => Statistical.Count(ctx, args, TallyAll.Subtotal100),
                104 => Statistical.Max(ctx, args, TallyNumbers.Subtotal100),
                105 => Statistical.Min(ctx, args, TallyNumbers.Subtotal100),
                106 => Product(ctx, args, TallyNumbers.Subtotal100),
                107 => Statistical.StDev(ctx, args, TallyNumbers.Subtotal100),
                108 => Statistical.StDevP(ctx, args, TallyNumbers.Subtotal100),
                109 => Sum(ctx, args, TallyNumbers.Subtotal100),
                110 => Statistical.Var(ctx, args, TallyNumbers.Subtotal100),
                111 => Statistical.VarP(ctx, args, TallyNumbers.Subtotal100),
                _ => throw new UnreachableException(),
            };
        }

        private static AnyValue Aggregate(CalcContext ctx, Span<AnyValue> args)
        {
            if (!ToNumber(args[0], ctx).TryPickT0(out var functionNumber, out var error) || !ToNumber(args[1], ctx).TryPickT0(out var optionNumber, out error))
                return error;

            var function = Math.Truncate(functionNumber);
            var option = Math.Truncate(optionNumber);
            if (function is < 1 or > 19 || option is < 0 or > 7)
                return GetErrorValue(args[2..]) ?? XLError.IncompatibleValue;

            var skipHiddenRows = option is 1 or 3 or 5 or 7;
            var skipErrors = option is 2 or 3 or 6 or 7;
            var skipSubtotals = option < 4;
            var tally = TallyNumbers.Create(GetValues, skipErrors || function == 2);
            if (function >= 14)
            {
                if (args.Length != 4)
                    return XLError.IncompatibleValue;

                if (args[2].TryPickError(out error))
                    return error;

                // A cell with an error is not a valid last argument.
                if (args[3].IsReference && args[3].TryPickSingleError(ctx, out _))
                    return XLError.IncompatibleValue;

                var last = ctx.UseImplicitIntersection ? args[3].ImplicitIntersection(ctx) : args[3];
                var isSingle = last.TryPickSingleOrMultiValue(out var single, out var k, ctx);

                // Excel converts the last argument to a number before it reads the values.
                if (isSingle && !single.ToNumber(ctx).TryPickT0(out _, out error))
                    return error;

                // An option to skip errors does not skip a reference or an array of an array. An error of a value is before the error
                // of an array. A lambda is an error value.
                List<double> numbers = [];
                if (args[2].TryPickArray(out var referenceValues) && referenceValues.HasReferences)
                    args[2] = referenceValues = NestedArray.ReadLambdas(referenceValues, ctx);

                var hasArray = referenceValues is not null && NestedArray.ContainsArray(referenceValues, ctx);
                if (hasArray)
                    args[2] = referenceValues = NestedArray.Replace(referenceValues!, string.Empty, ctx);

                var hasReference = referenceValues?.ContainsReference(ctx) == true;
                error = XLError.IncompatibleValue;
                var isError = hasReference || !Statistical.GetNumbers(ctx, args.Slice(2, 1), tally).TryPickT0(out numbers!, out error);
                if (!isError && hasArray)
                    (isError, error) = (true, XLError.NoValueAvailable);

                if (isError)
                    return isSingle ? error : new ScalarArray(error, k!.Width, k.Height);

                var result = Statistical.Aggregate(ctx, (int)function, numbers, isSingle ? new ScalarArray(single, 1, 1) : k);
                return isSingle && result.TryPickArray(out var array) ? array[0, 0].ToAnyValue() : result;
            }

            // The other functions accept only references.
            var references = args[2..];
            if (GetReferenceError(references) is { } referenceError)
            {
                if (!ctx.IsArrayFormula)
                    return referenceError;

                // Only the first reference is not calculated for each item, e.g. AGGREGATE(9,4,A1,{1,2}) has two results.
                Array? errors = null;
                var hasItems = false;
                for (var i = 2; i < args.Length; ++i)
                {
                    Array? items;
                    if (args[i].TryPickError(out var argumentError))
                        items = new ScalarArray(argumentError, 1, 1);
                    else if (i > 2 && args[i].TryPickArray(out items) && items is not LambdaArray)
                        hasItems = true;
                    else
                        continue;

                    if (errors is not null)
                    {
                        // The first error of the arguments is the result of an item.
                        var (height, width) = (Math.Max(errors.Height, items.Height), Math.Max(errors.Width, items.Width));
                        var firstErrors = errors.Broadcast(height, width).Apply(items.Broadcast(height, width), static (in left, in right, _) => left.IsError ? left : right, ctx);
                        if (!firstErrors.TryPickArray(out items))
                            return firstErrors;
                    }

                    errors = items;
                }

                return hasItems ? errors!.Apply(static item => item.IsError ? item : XLError.IncompatibleValue, ctx) : referenceError;
            }

            switch (function)
            {
                case 1:
                    return Statistical.Average(ctx, references, tally);
                case 2:
                    return Statistical.Count(ctx, references, tally);
                case 3:
                    return Statistical.Count(ctx, references, TallyAll.CreateCount(skipErrors ? GetValuesWithoutErrors : GetValues));
                case 4:
                    return Statistical.Max(ctx, references, tally);
                case 5:
                    return Statistical.Min(ctx, references, tally);
                case 6:
                    return Product(ctx, references, tally);
                case 7:
                    return Statistical.StDev(ctx, references, tally);
                case 8:
                    return Statistical.StDevP(ctx, references, tally);
                case 9:
                    return Sum(ctx, references, tally);
                case 10:
                    return Statistical.Var(ctx, references, tally);
                case 11:
                    return Statistical.VarP(ctx, references, tally);
                default:
                    return Statistical.GetNumbers(ctx, references, tally).TryPickT0(out var values, out error)
                        ? Statistical.Aggregate(ctx, (int)function, values, null)
                        : error;
            }

            IEnumerable<ScalarValue> GetValues(CalcContext context, Reference reference)
            {
                // Without an option for hidden rows, the rows that a filter hides also have a value.
                return context.GetFilteredNonBlankValues(reference, skipHiddenRows, skipFilteredRows: false, skipSubtotals);
            }

            IEnumerable<ScalarValue> GetValuesWithoutErrors(CalcContext context, Reference reference)
            {
                return GetValues(context, reference).Where(static x => !x.IsError);
            }
        }

        private static AnyValue PercentOf(CalcContext ctx, Span<AnyValue> args)
        {
            // Microsoft describes the function as SUM(data_subset)/SUM(data_all), so it uses the rules of SUM.
            var subset = Sum(ctx, args[..1]);
            var isValue = args[0].TryPickScalar(out _, out _);
            if (subset.IsError && isValue)
                return subset;

            // An error of the second argument has priority over the error of a cell in the first one.
            var all = Sum(ctx, args[1..]);
            if (subset.IsError && !(all.IsError && args[1].TryPickScalar(out _, out _)))
                return XLError.NumberInvalid;

            return all.IsError ? GetError(args[1], all) : AnyValue.BinaryDiv(subset, all, ctx);

            // The error of a cell or of an array is not the result.
            static AnyValue GetError(in AnyValue arg, in AnyValue sum) => arg.TryPickScalar(out _, out _) ? sum : XLError.NumberInvalid;
        }

        internal static AnyValue Sum(CalcContext ctx, Span<AnyValue> args)
        {
            return Sum(ctx, args, TallyNumbers.Default);
        }

        internal static AnyValue Sum(CalcContext ctx, Span<AnyValue> args, ITally tally)
        {
            return tally.Tally(ctx, args, new RunningSum()).TryPickT0(out var sum, out var error) ? sum.Corrected : error;
        }

        /// <summary>
        /// Get the sum without the correction of a last result that is almost zero.
        /// </summary>
        internal static AnyValue SumWithoutCorrection(CalcContext ctx, Span<AnyValue> args, ITally tally)
        {
            return tally.Tally(ctx, args, new RunningSum()).TryPickT0(out var sum, out var error) ? sum.Total : error;
        }

        private static AnyValue SumIf(CalcContext ctx, AnyValue range, ScalarValue selectionCriteria, AnyValue sumRange)
        {
            // Sum range is optional. If not specified, use the range as the sum range.
            if (sumRange.IsBlank)
                sumRange = range;

            var tally = new TallyCriteria();
            if (Criteria.IsTooLong(selectionCriteria))
                return XLError.IncompatibleValue;

            var criteria = Criteria.Create(selectionCriteria, ctx.Culture, ctx.TimeProvider, ctx.Use1904DateSystem);

            // Excel doesn't support anything but area in the syntax, but we need to deal with it somehow.
            if (!range.TryPickSearchedArea(out var area, out var areaError))
                return areaError;

            if (!sumRange.TryPickSearchedArea(out _, out var sumAreaError))
                return sumAreaError;

            tally.Add(area, criteria);

            return SumWithoutCorrection(ctx, new[] { sumRange }, tally);
        }

        private static AnyValue SumIfs(CalcContext ctx, AnyValue sumRange, List<(AnyValue Range, ScalarValue Criteria)> criteriaRanges)
        {
            if (!sumRange.TryPickSearchedArea(out var sumArea, out var sumAreaError))
                return sumAreaError;

            var tally = new TallyCriteria();
            foreach (var (selectionRange, selectionCriteria) in criteriaRanges)
            {
                if (Criteria.IsTooLong(selectionCriteria))
                    return XLError.IncompatibleValue;

                var criteria = Criteria.Create(selectionCriteria, ctx.Culture, ctx.TimeProvider, ctx.Use1904DateSystem);
                if (!selectionRange.TryPickSearchedArea(out var selectionArea, out var selectionAreaError))
                    return selectionAreaError;

                // All areas must have same size, that is different
                // from SUMIF where areas can have different size.
                if (sumArea.RowSpan != selectionArea.RowSpan ||
                    sumArea.ColumnSpan != selectionArea.ColumnSpan)
                    return XLError.IncompatibleValue;

                tally.Add(selectionArea, criteria);
            }

            return SumWithoutCorrection(ctx, new[] { sumRange }, tally);
        }

        /// <summary>
        /// Sum a function of each pair of values at the same position (row by row). Arrays can have
        /// a different shape, but must have the same number of values. A pair with a non-number is skipped.
        /// </summary>
        private static AnyValue SumOfPairs(CalcContext ctx, Array xArray, Array yArray, Func<double, double, double> pairFunc)
        {
            if (Statistical.GetErrorOfSingleValue(xArray) is { } singleXError)
                return singleXError;

            if (Statistical.GetErrorOfSingleValue(yArray) is { } singleYError)
                return singleYError;

            var count = xArray.Width * xArray.Height;
            var yCount = yArray.Width * yArray.Height;
            if (count != yCount)
                return XLError.NoValueAvailable;

            var sum = 0.0;
            var hasPair = false;
            XLError? yError = null;
            for (var i = 0; i < count; ++i)
            {
                ctx.ThrowIfCancelled();
                var x = xArray[i / xArray.Width, i % xArray.Width];
                var y = yArray[i / yArray.Width, i % yArray.Width];

                // The first error of x has a priority over any error of y.
                if (x.TryPickError(out var error))
                    return Statistical.GetErrorOfSample(error);

                if (y.TryPickError(out error))
                    yError ??= Statistical.GetErrorOfSample(error);
                else if (x.TryPickNumber(out var xNumber) && y.TryPickNumber(out var yNumber))
                {
                    sum = RegisterMath.Add(sum, pairFunc(xNumber, yNumber));
                    hasPair = true;
                }
            }

            if (yError is not null)
                return yError.Value;

            if (!hasPair && !(Statistical.HasNumber(xArray) && Statistical.HasNumber(yArray)))
                return XLError.DivisionByZero;

            return sum;
        }

        private static AnyValue SumProduct(CalcContext ctx, Array[] areas)
        {
            if (areas.Length < 1)
                return XLError.IncompatibleValue;

            var width = areas[0].Width;
            var height = areas[0].Height;
            var haveSameSize = true;
            foreach (var area in areas)
            {
                // A single value or a single cell can't be blank. Its error has priority over the other arguments. An array with
                // one item has the rules of the other arrays.
                if (area is ScalarArray)
                {
                    var value = area[0, 0];
                    if (value.IsBlank)
                        return XLError.IncompatibleValue;

                    if (value.TryPickError(out var valueError))
                        return valueError;
                }

                haveSameSize &= area.Width == width && area.Height == height;
            }

            if (!haveSameSize)
                return TryGetFirstError(ctx, areas, out var itemError) ? itemError : XLError.IncompatibleValue;

            // Calculate SumProduct
            var sum = 0.0;
            for (var rowIdx = 0; rowIdx < height; ++rowIdx)
            {
                for (var colIdx = 0; colIdx < width; ++colIdx)
                {
                    var product = 1.0;
                    foreach (var area in areas)
                    {
                        ctx.ThrowIfCancelled();
                        var scalar = area[rowIdx, colIdx];

                        if (scalar.IsError)
                        {
                            TryGetFirstError(ctx, areas, out var error);
                            return error;
                        }

                        if (!scalar.TryPickNumber(out var number))
                            number = 0;

                        product = XLMath.ToZeroIfSubnormal(RegisterMath.Multiply(product, number));
                    }

                    sum = RegisterMath.Add(sum, product);
                }
            }

            return sum;

            // Excel reads one argument after the other.
            static bool TryGetFirstError(CalcContext ctx, Array[] areas, out XLError error)
            {
                foreach (var area in areas)
                {
                    foreach (var value in ctx.GetNonBlankValues(area))
                    {
                        if (value.TryPickError(out error))
                            return true;
                    }
                }

                error = default;
                return false;
            }
        }

        private static AnyValue SumSq(CalcContext ctx, Span<AnyValue> args)
        {
            var result = TallyNumbers.Default.Tally(ctx, args, new SumSqState(0.0));
            if (!result.TryPickT0(out var sumSq, out var error))
                return error;

            return sumSq.Sum;
        }

        private static AnyValue SumX2MY2(CalcContext ctx, Array[] arrays)
        {
            return SumOfPairs(ctx, arrays[0], arrays[1], static (x, y) => RegisterMath.Subtract(Square(x), Square(y)));
        }

        private static AnyValue SumX2PY2(CalcContext ctx, Array[] arrays)
        {
            return SumOfPairs(ctx, arrays[0], arrays[1], static (x, y) => RegisterMath.Add(Square(x), Square(y)));
        }

        private static AnyValue SumXMY2(CalcContext ctx, Array[] arrays)
        {
            return SumOfPairs(ctx, arrays[0], arrays[1], static (x, y) => Square(RegisterMath.Subtract(x, y)));
        }

        private static double Square(double number) => XLMath.ToZeroIfSubnormal(RegisterMath.Multiply(number, number));

        private static ScalarValue Tan(double radians)
        {
            if (Math.Abs(radians) >= MaxAngle)
                return XLError.NumberInvalid;

            return CircularMath.Tan(radians);
        }

        private static ScalarValue Tanh(double number)
        {
            return XLMath.ToZeroIfSubnormal(ElementaryMath.Tanh(number));
        }

        private static ScalarValue Trunc(CalcContext ctx, double number, double digits)
        {
            return XLMath.RoundDown(number, digits);
        }

        private static Dictionary<int, IReadOnlyList<(string Symbol, int Value)>> BuildRomanForms()
        {
            // Roman numbers can have several forms and each one has a different set of possible values.
            // In Excel, each successive one has more subtract values than previous one.
            var allForms = new Dictionary<int, IReadOnlyList<(string Symbol, int Value)>>();
            var form0 = new List<(string Symbol, int Value)>
            {
                ("M", 1000), ("CM", 900),
                ("D", 500), ("CD", 400),
                ("C", 100), ("XC", 90),
                ("L", 50), ("XL", 40),
                ("X", 10), ("IX", 9),
                ("V", 5), ("IV", 4),
                ("I", 1),
            };
            allForms.Add(0, form0);

            var form1Additions = new (string Symbol, int Value)[]
            {
                ("LM", 950),
                ("LD", 450),
                ("VC", 95),
                ("VL", 45),
            };
            var form1 = form0.Concat(form1Additions).OrderByDescending(x => x.Value).ToArray();
            allForms.Add(1, form1);

            var form2Additions = new (string Symbol, int Value)[]
            {
                ("XM", 990),
                ("XD", 490),
                ("IC", 99),
                ("IL", 49),
            };
            var form2 = form1.Concat(form2Additions).OrderByDescending(x => x.Value).ToArray();
            allForms.Add(2, form2);

            var form3Additions = new (string Symbol, int Value)[]
            {
                ("VM", 995),
                ("VD", 495),
            };
            var form3 = form2.Concat(form3Additions).OrderByDescending(x => x.Value).ToArray();
            allForms.Add(3, form3);

            var form4Additions = new (string Symbol, int Value)[]
            {
                ("IM", 999),
                ("ID", 499),
            };
            var form4 = form3.Concat(form4Additions).OrderByDescending(x => x.Value).ToArray();
            allForms.Add(4, form4);
            return allForms;
        }

        private readonly record struct SumSqState(double Sum) : ITallyState<SumSqState>
        {
            public SumSqState Tally(double number)
            {
                return new SumSqState(RegisterMath.Add(Sum, Square(number)));
            }
        }

        private readonly record struct ProductState(double Product, bool HasValues) : ITallyState<ProductState>
        {
            public ProductState Tally(double number) => new(HasValues ? XLMath.ToZeroIfSubnormal(RegisterMath.Multiply(Product, number)) : number, true);
        }
    }
}
