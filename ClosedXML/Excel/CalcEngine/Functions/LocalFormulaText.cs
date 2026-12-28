using System;
using System.Globalization;
using System.Text;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// The text of a formula as Excel shows it in a culture. The culture has its own decimal separator, separator of arguments and
/// separator of the columns of an array, e.g. <c>SUM(1,5;{1,5\2;3\4})</c> in German. The names of the functions stay in English.
/// These are the separators of Excel for Windows with the English display language. Excel for Mac has other ones for an array.
/// </summary>
internal static class LocalFormulaText
{
    /// <summary>
    /// Get the separator of the arguments of a function.
    /// </summary>
    internal static string GetListSeparator(CultureInfo culture)
    {
        // The separator can't be the decimal separator, so Excel uses a semicolon in this case.
        var separator = culture.TextInfo.ListSeparator;
        return separator == culture.NumberFormat.NumberDecimalSeparator ? ";" : separator;
    }

    /// <summary>
    /// Get the separator of the columns in the text of an array.
    /// </summary>
    internal static char GetColumnSeparator(CultureInfo culture) => culture.NumberFormat.NumberDecimalSeparator == "," ? '\\' : ',';

    /// <summary>
    /// Change the separators of a formula to the separators of a culture.
    /// </summary>
    /// <param name="formula">The formula with the separators of a file.</param>
    /// <param name="culture">The culture of the result.</param>
    internal static string FromFileText(string formula, CultureInfo culture)
    {
        var listSeparator = GetListSeparator(culture);
        var decimalSeparator = culture.NumberFormat.NumberDecimalSeparator;
        var columnSeparator = GetColumnSeparator(culture);
        if (listSeparator == "," && decimalSeparator == "." && columnSeparator == ',')
            return formula;

        var result = new StringBuilder(formula.Length + 8);
        var isArray = false;
        for (var i = 0; i < formula.Length;)
        {
            var length = GetNameOrTextLength(formula.AsSpan(i));
            if (length > 0)
            {
                result.Append(formula, i, length);
                i += length;
                continue;
            }

            var c = formula[i];
            switch (c)
            {
                // The braces of an array formula are around the equals sign.
                case '{':
                    isArray = !formula.AsSpan(i + 1).StartsWith("=");
                    result.Append(c);
                    break;
                case '}':
                    isArray = false;
                    result.Append(c);
                    break;
                case ',' when isArray:
                    result.Append(columnSeparator);
                    break;
                case ',':
                    result.Append(listSeparator);
                    break;
                case '.' when IsDecimalPoint(formula, i):
                    result.Append(decimalSeparator);
                    break;
                default:
                    result.Append(c);
                    break;
            }

            i++;
        }

        return result.ToString();
    }

    /// <summary>
    /// Get the length of the text or of the name at the start of a part of a formula. A name can be in quotes or in brackets.
    /// </summary>
    private static int GetNameOrTextLength(ReadOnlySpan<char> formula)
    {
        var first = formula[0];
        if (first is '"' or '\'')
        {
            var end = formula[1..].IndexOf(first);
            return end < 0 ? formula.Length : end + 2;
        }

        if (first == '[')
            return GetBracketLength(formula);

        if (!char.IsLetter(first) && !char.IsSurrogate(first) && first != '$' && !SheetNameText.IsNameCharacter(first, isFirst: true))
            return 0;

        var length = 1;
        while (length < formula.Length && IsNameCharacter(formula[length]))
            length++;

        return length;

        static bool IsNameCharacter(char c)
        {
            // Some scripts write a vowel or an accent with a mark after the letter.
            return c == '$' || SheetNameText.IsNameCharacter(c, isFirst: false) || char.IsLetterOrDigit(c) ||
                   char.GetUnicodeCategory(c) is UnicodeCategory.NonSpacingMark or UnicodeCategory.SpacingCombiningMark or UnicodeCategory.EnclosingMark;
        }
    }

    /// <summary>
    /// Get the length of the column name of a table, e.g. <c>[1.5]</c>. The brackets around several names, e.g.
    /// <c>[[#This Row],[a]]</c>, have a separator between the names, so only the first bracket has the length 0.
    /// </summary>
    private static int GetBracketLength(ReadOnlySpan<char> formula)
    {
        if (formula.Length > 1 && formula[1..].TrimStart(' ').StartsWith("["))
            return 0;

        for (var i = 1; i < formula.Length; ++i)
        {
            // An apostrophe is before a special character in the name of a column.
            if (formula[i] == '\'')
                i++;
            else if (formula[i] == ']')
                return i + 1;
        }

        return formula.Length;
    }

    /// <summary>
    /// Is the point at the index in a number? A point beside a colon is a part of a trimmed range, e.g. <c>1.:.3</c>.
    /// </summary>
    private static bool IsDecimalPoint(string formula, int index)
    {
        var previous = index > 0 ? formula[index - 1] : default;
        var next = index + 1 < formula.Length ? formula[index + 1] : default;
        return previous != ':' && next != ':' && (char.IsAsciiDigit(previous) || char.IsAsciiDigit(next));
    }
}
