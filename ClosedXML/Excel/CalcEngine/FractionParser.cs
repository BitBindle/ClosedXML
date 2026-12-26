using System;
using System.Globalization;

namespace ClosedXML.Excel.CalcEngine
{
    /// <summary>
    /// Parse a fraction for text-to-number type coercion.
    /// </summary>
    /// <remarks>
    /// The accepted text is <c>^([0-9]+) ([0-9]{1,5})/([0-9]{1,5})$</c>. <see cref="NumberTextParser"/> reads
    /// the sign and the spaces around the fraction.
    /// </remarks>
    internal static class FractionParser
    {
        private const int MaxFractionDigits = 5;

        /// <summary>
        /// Parse the fraction.
        /// </summary>
        /// <param name="s">The text to parse.</param>
        /// <param name="isPercent">Is the fraction a percentage? Then the method divides both parts by 100 before it adds them, as Excel.</param>
        /// <param name="result">The value of the fraction.</param>
        public static bool TryParse(ReadOnlySpan<char> s, bool isPercent, out double result)
        {
            result = default;
            var wholeNumberDigits = ReadDigits(s, 0);
            if (wholeNumberDigits.IsEmpty)
                return false;

            var i = wholeNumberDigits.Length;
            if (i >= s.Length || s[i] != ' ')
                return false;

            var numeratorDigits = ReadDigits(s, i + 1);
            if (numeratorDigits.IsEmpty || numeratorDigits.Length > MaxFractionDigits)
                return false;

            i += 1 + numeratorDigits.Length;
            if (i >= s.Length || s[i] != '/')
                return false;

            var denominatorDigits = ReadDigits(s, i + 1);
            if (denominatorDigits.IsEmpty || denominatorDigits.Length > MaxFractionDigits)
                return false;

            if (i + 1 + denominatorDigits.Length != s.Length)
                return false;

            var denominator = ParseInt(denominatorDigits);
            if (denominator == 0 || denominator > short.MaxValue)
                return false;

            var numerator = ParseInt(numeratorDigits);
            if (numerator > short.MaxValue)
                return false;

            // The whole number can have many digits, so parse it as a double.
            var wholeNumber = double.Parse(wholeNumberDigits, NumberStyles.None, CultureInfo.InvariantCulture);
            var quotient = numerator / (double)denominator;
            var fraction = isPercent ? wholeNumber / 100 + quotient / 100 : wholeNumber + quotient;
            if (!double.IsFinite(fraction))
                return false;

            result = fraction;
            return true;
        }

        /// <summary>
        /// Get the ASCII digits at the <paramref name="index"/>. The result is empty if no digit is at the index.
        /// </summary>
        private static ReadOnlySpan<char> ReadDigits(ReadOnlySpan<char> s, int index)
        {
            var end = index;
            while (end < s.Length && char.IsAsciiDigit(s[end]))
                end++;

            return s[index..end];
        }

        /// <summary>
        /// Parse at most <see cref="MaxFractionDigits"/> ASCII digits.
        /// </summary>
        private static int ParseInt(ReadOnlySpan<char> digits)
        {
            var value = 0;
            foreach (var digit in digits)
                value = value * 10 + (digit - '0');

            return value;
        }
    }
}
