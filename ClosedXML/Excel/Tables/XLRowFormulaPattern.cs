using System;
using System.Collections.Generic;
using System.Globalization;

namespace ClosedXML.Excel
{
    /// <summary>
    /// The A1 texts that one formula has in the rows of a column. Only the numbers of the relative rows are different. The
    /// comparison with this pattern is faster than a conversion of each formula to R1C1.
    /// </summary>
    internal sealed class XLRowFormulaPattern
    {
        /// <summary>
        /// The parts of the text. A part is a text that is the same in all rows, or the distance of a relative row.
        /// </summary>
        private readonly List<(string? Text, int RowOffset)> _parts;

        private XLRowFormulaPattern(List<(string? Text, int RowOffset)> parts)
        {
            _parts = parts;
        }

        /// <summary>
        /// Create the pattern from the texts of the formula in two different rows.
        /// </summary>
        /// <returns>The pattern, or <c>null</c> if the texts have a different structure. For example, a relative row can be on
        /// the other side of the sheet.</returns>
        internal static XLRowFormulaPattern? Create(string text, int row, string otherText, int otherRow)
        {
            var parts = new List<(string? Text, int RowOffset)>();
            var start = 0;
            var i = 0;
            var j = 0;
            while (i < text.Length && j < otherText.Length)
            {
                var number = GetDigits(text, i);
                var otherNumber = GetDigits(otherText, j);
                if (number.IsEmpty || otherNumber.IsEmpty)
                {
                    if (text[i] != otherText[j])
                        return null;

                    ++i;
                    ++j;
                    continue;
                }

                if (!number.SequenceEqual(otherNumber))
                {
                    if (!TryGetOffset(number, row, out var offset) || !TryGetOffset(otherNumber, otherRow, out var otherOffset) || offset != otherOffset)
                        return null;

                    parts.Add((text[start..i], 0));
                    parts.Add((null, offset));
                    start = i + number.Length;
                }

                i += number.Length;
                j += otherNumber.Length;
            }

            if (i < text.Length || j < otherText.Length)
                return null;

            parts.Add((text[start..], 0));
            return new XLRowFormulaPattern(parts);

            static ReadOnlySpan<char> GetDigits(string text, int start)
            {
                var end = start;
                while (end < text.Length && char.IsAsciiDigit(text[end]))
                    ++end;

                return text.AsSpan(start, end - start);
            }

            static bool TryGetOffset(ReadOnlySpan<char> number, int row, out int offset)
            {
                var isNumber = int.TryParse(number, NumberStyles.None, CultureInfo.InvariantCulture, out var value);
                offset = value - row;
                return isNumber;
            }
        }

        /// <summary>
        /// Is the text the formula in the row? A formula with a different notation can be the same formula, but does not match.
        /// </summary>
        internal bool IsMatch(ReadOnlySpan<char> text, int row)
        {
            Span<char> number = stackalloc char[11];
            foreach (var (partText, rowOffset) in _parts)
            {
                int length;
                bool isPart;
                if (partText is not null)
                {
                    length = partText.Length;
                    isPart = text.StartsWith(partText, StringComparison.Ordinal);
                }
                else
                {
                    (row + rowOffset).TryFormat(number, out length, provider: CultureInfo.InvariantCulture);
                    isPart = text.StartsWith(number[..length], StringComparison.Ordinal);
                }

                if (!isPart)
                    return false;

                text = text[length..];
            }

            return text.IsEmpty;
        }
    }
}
