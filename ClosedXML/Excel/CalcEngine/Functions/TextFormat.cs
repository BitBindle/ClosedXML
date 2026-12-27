using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Numerics;
using System.Text;
using ExcelNumberFormat;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// A number format of a formula. The library for the number formats does not know some characters that Excel accepts. This class
/// writes them in a form that the library knows.
/// </summary>
internal sealed class TextFormat
{
    /// <summary>
    /// The letters without a meaning in a number format. Excel shows them as they are.
    /// </summary>
    private const string LiteralLetters = "cfijklopqrtuvwxzCFIJKLOPQRTUVWXZ";

    private NumberFormat _format;

    /// <summary>
    /// The format for a value with a fraction, if the format has a fixed numerator.
    /// </summary>
    private NumberFormat? _fractionFormat;
    private string? _numerator;

    /// <summary>
    /// The character in the formats for a slash that is not the slash of the fraction, e.g. in <c>0 1/8" km/h"</c>. It is
    /// <c>'\0'</c>, if the format has no such slash.
    /// </summary>
    private char _literalSlash;
    private char _endOfText;
    private readonly LocaleCultureResolver? _resolver;
    private readonly bool _isLiteral;
    private readonly bool _showsSignOfSmallNumber;
    private readonly bool _hasSections;

    private bool _showsSystemTime;

    /// <summary>
    /// The parts of a date that replace a placeholder in the text.
    /// </summary>
    private IReadOnlyList<(LocalFormatCode.DatePart Part, NumberFormat Format)> _dateParts = [];

    /// <summary>
    /// Has the format only one section, and has this section a fraction?
    /// </summary>
    private bool _isFraction;

    /// <summary>
    /// Is the denominator of the fraction a number, e.g. in <c>?/8</c>?
    /// </summary>
    private bool _hasFixedDenominator;

    private TextFormat(NumberFormat format, LocaleCultureResolver? resolver, bool isDate, bool isLiteral, bool hasSections, bool showsSignOfSmallNumber)
    {
        _resolver = resolver;
        _isLiteral = isLiteral;
        _format = format;
        _showsSignOfSmallNumber = showsSignOfSmallNumber;
        _hasSections = hasSections;
        IsDate = isDate || format.IsDateTimeFormat || format.IsTimeSpanFormat;
    }

    /// <summary>
    /// Does the format show a part of a date or of a time? Then the number must be a valid date.
    /// </summary>
    internal bool IsDate { get; }

    internal string Format(object value, CultureInfo culture, bool use1904DateSystem)
    {
        // A larger number can have more than 15 digits before the decimal separator.
        const double maxExact = 1e15;
        if (value is not double number)
            return _format.Format(value, culture, use1904DateSystem, _resolver);

        // The library adds a minus sign only to digits.
        if (_isLiteral && number < 0)
            return "-" + _format.Format(-number, culture, use1904DateSystem, _resolver);

        var text = Math.Abs(number) >= maxExact
            ? FormatLargeNumber(number, culture, use1904DateSystem)
            : _format.Format(IsDate ? number : SignificantDigits.Limit(LimitSmallNumber(number)), culture, use1904DateSystem, _resolver);

        if (IsDate && IsEndOfLastDay(Math.Abs(number), use1904DateSystem) && text == ToText(number))
        {
            // The library gives the text of the number for a time that rounds to a day after the last day. A section with a number can
            // also give this text. But only that section gives the text of an earlier time.
            var earlier = number - Math.CopySign(0.01, number);
            if (_format.Format(earlier, culture, use1904DateSystem, _resolver) != ToText(earlier))
                throw new FormatException("The time rounds to a day after the last day.");
        }

        if (_isFraction)
            text = LimitFraction(text, number < 0);
        else if (number < 0 && !_hasSections && !IsDate)
            text = RemoveSignOfZero(text, culture, use1904DateSystem);

        if (_fractionFormat is not null && text.Contains('/'))
            text = ReplaceNumerator(_fractionFormat.Format(number, culture, use1904DateSystem));

        // The time of the operating system. Excel has a usual space where .NET has a narrow one in English. In a different section, a
        // narrow space can be the group separator.
        if (_showsSystemTime && culture.NumberFormat.NumberGroupSeparator is not "\u202F")
            text = text.Replace('\u202F', ' ');

        // The end of the text has the parts that only the library needs.
        var end = _endOfText == default ? -1 : text.LastIndexOf(_endOfText);
        if (end >= 0)
            text = text[..end];

        // The section that shows the number does not have each part.
        foreach (var (part, format) in _dateParts)
        {
            if (text.Contains(part.Placeholder))
                text = text.Replace(part.Placeholder.ToString(), FormatDatePart(format, Math.Abs(number), culture, use1904DateSystem), StringComparison.Ordinal);
        }

        return _literalSlash == default ? text : text.Replace(_literalSlash, '/');

        string ToText(double value) => value.ToString("G15", culture);
    }

    /// <summary>
    /// Is the time in the last seconds of 9999-12-31?
    /// </summary>
    private static bool IsEndOfLastDay(double number, bool use1904DateSystem)
    {
        const double lastSeconds = 0.0001;
        return number >= (use1904DateSystem ? XLHelper.Calendar1904UpperLimit : XLHelper.Calendar1900UpperLimit) - lastSeconds;
    }

    private string FormatDatePart(NumberFormat format, double number, CultureInfo culture, bool use1904DateSystem)
    {
        var text = format.Format(number, culture, use1904DateSystem, _resolver);
        var start = text.IndexOf(LocalFormatCode.PartMark) + 1;
        return text[start..text.LastIndexOf(LocalFormatCode.PartMark)];
    }

    /// <summary>
    /// Excel does not show a numerator above 32767 for a fixed denominator. A fraction of 0 has no sign, but the format can have a
    /// hyphen as text.
    /// </summary>
    private string LimitFraction(string text, bool isNegative)
    {
        var (start, end) = GetNumerator(text);
        if (end <= start)
            return text;

        if (_hasFixedDenominator && (!int.TryParse(text.AsSpan(start, end - start), NumberStyles.None, CultureInfo.InvariantCulture, out var numerator) || numerator > short.MaxValue))
            throw new FormatException("The numerator is too large.");

        var isZero = text.AsSpan(0, end).IndexOfAnyInRange('1', '9') < 0;
        return isNegative && isZero && text.StartsWith('-') ? text[1..] : text;
    }

    /// <summary>
    /// Excel does not show the sign of a negative number that rounds to zero.
    /// </summary>
    private string RemoveSignOfZero(string text, CultureInfo culture, bool use1904DateSystem)
    {
        if (!text.StartsWith('-'))
            return text;

        var zero = _format.Format(0d, culture, use1904DateSystem, _resolver);
        return text.AsSpan(1).SequenceEqual(zero) ? zero : text;
    }

    private static (int Start, int End) GetNumerator(string text)
    {
        var end = text.IndexOf('/');
        var start = end;
        while (start > 0 && char.IsAsciiDigit(text[start - 1]))
            start--;

        return (start, end);
    }

    private string ReplaceNumerator(string text)
    {
        var (start, end) = GetNumerator(text);
        return string.Concat(text.AsSpan(0, start), _numerator, text.AsSpan(end));
    }

    /// <summary>
    /// Excel shows zero for a number that has fewer digits than other numbers because of its small exponent. The number still
    /// selects the section of the format, but a positive number below 1E-309 does not.
    /// </summary>
    private double LimitSmallNumber(double number)
    {
        const double minNormal = 2.2250738585072014e-308;
        const double minPositive = 1e-309;
        if (Math.Abs(number) >= minNormal)
            return number;

        return _showsSignOfSmallNumber && number is < 0 or >= minPositive ? number : 0;
    }

    /// <summary>
    /// Format a number of which Excel shows only the first 15 digits. The other digits are zeros. The library writes all digits of
    /// the binary number.
    /// </summary>
    private string FormatLargeNumber(double number, CultureInfo culture, bool use1904DateSystem)
    {
        var significant = SignificantDigits.Read(Math.Abs(number));
        var digits = significant.ToWholeNumber();
        var rounded = significant.ToDouble();
        if (double.IsInfinity(rounded))
            return _format.Format(number, culture, use1904DateSystem, _resolver);

        // The binary number of 1E60 is 9.99E59. The next number has the correct first digits.
        if (new BigInteger(rounded) < digits)
            rounded = Math.BitIncrement(rounded);

        var binaryDigits = new BigInteger(rounded);
        var text = _format.Format(Math.CopySign(rounded, number), culture, use1904DateSystem, _resolver);
        return ReplaceDigits(text, binaryDigits.ToString(CultureInfo.InvariantCulture), digits.ToString(CultureInfo.InvariantCulture));
    }

    /// <summary>
    /// Replace the digits of a number in a text. The number can have separators of thousands and other characters between its digits.
    /// </summary>
    private static string ReplaceDigits(string text, string oldDigits, string newDigits)
    {
        Span<int> positions = stackalloc int[oldDigits.Length];
        for (var start = text.IndexOf(oldDigits[0]); start >= 0; start = text.IndexOf(oldDigits[0], start + 1))
        {
            var count = 0;
            for (var i = start; i < text.Length && count < oldDigits.Length; i++)
            {
                if (!char.IsAsciiDigit(text[i]))
                    continue;

                if (text[i] != oldDigits[count])
                    break;

                positions[count++] = i;
            }

            if (count < oldDigits.Length)
                continue;

            var result = text.ToCharArray();
            for (var i = 0; i < positions.Length; i++)
                result[positions[i]] = newDigits[i];

            return new string(result);
        }

        return text;
    }

    /// <summary>
    /// Create the format.
    /// </summary>
    /// <param name="text">The text of the format.</param>
    /// <param name="culture">The culture of the format. The names, the letters of a date and the separators depend on it.</param>
    /// <returns>The format, or null if Excel does not accept the text.</returns>
    internal static TextFormat? TryCreate(string text, CultureInfo culture)
    {
        if (LocalFormatCode.Read(text, culture) is not var (code, dateParts))
            return null;

        text = code;
        var isFormatDate = false;
        var hasSections = false;
        var hasFraction = false;
        var hasExponent = false;
        var names = TextFormatNames.Get(culture);
        var isJapanese = culture.TwoLetterISOLanguageName == "ja";
        var numerator = default(Range);
        var hasFixedDenominator = false;
        var slashIndex = 0;
        var result = new StringBuilder(text.Length + 8);
        var section = new FormatSection();
        var sectionIndex = 0;
        var sectionStart = 0;
        var resultStart = 0;
        var condition = string.Empty;
        var system = SystemPattern.None;
        var showsSystemTime = false;
        var endOfText = LocalFormatCode.PartMark;
        while (dateParts.Count > 0 && text.Contains(endOfText))
            endOfText--;

        for (var i = 0; i < text.Length;)
        {
            var rest = text.AsSpan(i);
            var length = GetTokenLength(rest);
            var token = ToAscii(rest[..length]);
            if (token[0] is not (';' or '[' or '/') && !section.TryAdd(token, length < rest.Length ? rest[length] : default, IsDatePart(token, dateParts, culture)))
                return null;

            switch (token[0])
            {
                case ';':
                    if (!section.IsValid(sectionIndex, isLast: false))
                        return null;

                    EndSection();
                    hasSections = true;
                    section = new FormatSection();
                    sectionIndex++;
                    sectionStart = i + 1;
                    result.Append(';');
                    resultStart = result.Length;
                    condition = string.Empty;
                    system = SystemPattern.None;
                    break;

                // The function does not repeat the character after * to the width of a cell.
                case '*':
                    if (length == 1 || IsWide(token[1]))
                        return null;

                    AppendSeparator(result);
                    break;

                // A sign needs a character after it.
                case '\\' or '_' when length == 1:
                    return null;

                case '"' when length == 1 || token[^1] != '"':
                    return null;

                // The library reads only one UTF-16 code unit after these signs.
                case '\\' when length > 2:
                    result.Append('"').Append(token[1..]).Append('"');
                    break;

                case '_' when length > 2:
                    result.Append("\" \"");
                    break;

                case '[':
                    if (!IsValidBracket(token, names) || !section.TryAddBracket(token[1..^1]))
                        return null;

                    section.IsJapanese |= LanguageNames.IsJapanese(token[1..^1]);
                    if (token[1] == '$')
                    {
                        // The symbol of a currency can have a space at its end.
                        if (GetSystemPattern(token[2..^1]) is not SystemPattern.None and var pattern)
                            system = pattern;

                        result.Append(token);
                    }
                    else if (!IsCondition(token))
                    {
                        result.Append(token[..^1].TrimEnd(' ')).Append(']');
                    }
                    else if (ReadCondition(token, '.') is { } sectionCondition)
                    {
                        condition = sectionCondition;
                        result.Append(sectionCondition);
                    }
                    else
                    {
                        return null;
                    }

                    break;

                // The letter n has no meaning, but Excel does not accept it.
                case 'n' or 'N':
                    return null;

                // The era of a year. Only Japanese has one.
                case 'g' or 'G' when !IsGeneral(token):
                    if (section.IsJapanese || isJapanese)
                        result.Append(token);
                    else
                        AppendSeparator(result);

                    break;

                case 'a' or 'A' when IsRepeated(token):
                    AppendLetterA(result, token, culture);
                    break;

                case '/':
                    if (!section.TryAddSlash(text.AsSpan(sectionStart, i - sectionStart), text.AsSpan(i + 1)))
                        return null;

                    hasFraction = true;
                    numerator = GetFixedNumerator(result);
                    hasFixedDenominator = IsFixedDenominator(text.AsSpan(i + 1).TrimStart(' '));
                    slashIndex = result.Length;
                    result.Append('/');
                    break;

                case >= '\u0080':
                    result.Append('"').Append(token).Append('"');
                    break;

                default:
                    if (LiteralLetters.Contains(token[0]))
                    {
                        result.Append('"').Append(token).Append('"');
                        break;
                    }

                    hasExponent |= token[0] == 'E';
                    if (result.Length > 0 && char.ToLowerInvariant(result[^1]) == char.ToLowerInvariant(token[0]))
                        AppendSeparator(result);

                    result.Append(token);

                    // Only a capital E before a sign is an exponent. For the library, a small letter is one too.
                    if (token[0] == 'e' && length < rest.Length && rest[length] is '+' or '-')
                        AppendSeparator(result);

                    break;
            }

            i += length;
        }

        if (!section.IsValid(sectionIndex, isLast: true))
            return null;

        var isLiteral = !hasSections && section.IsLiteral && system == SystemPattern.None;
        EndSection();

        // An empty format shows the number, but Excel shows nothing for a format without a visible part, e.g. "ggg".
        if (result.Length == 0)
            result.Append("\"\"");

        var showsSignOfSmallNumber = (hasSections || hasFraction) && !hasExponent;
        var formatText = result.ToString();
        var format = new TextFormat(new NumberFormat(formatText), LanguageNames.GetResolver(text), isFormatDate, isLiteral, hasSections, showsSignOfSmallNumber);
        format._showsSystemTime = showsSystemTime;
        if (dateParts.Count > 0)
        {
            format._endOfText = endOfText;
            format._dateParts = [.. dateParts.Select(part => (part, new NumberFormat(part.Format)))];
        }

        format._isFraction = !hasSections && !format.IsDate && section.HasOneSlash;
        format._hasFixedDenominator = hasFixedDenominator;
        if (format._isFraction)
            format.SetFraction(formatText, slashIndex, numerator);

        return format;

        void EndSection()
        {
            isFormatDate |= section.IsDate;

            if (dateParts.Count > 0 && section.IsDate)
                AddEndOfText();

            if (system == SystemPattern.None || section.IsText)
                return;

            // Excel shows the long date or the time of the operating system in place of a section for a number.
            isFormatDate = true;
            showsSystemTime |= system == SystemPattern.Time;
            result.Length = resultStart;
            result.Append(condition).Append(system == SystemPattern.Time ? "[$-F400]h:mm:ss" : "[$-F800]yyyy");
        }

        // The library does not know the marks. For it, a section with only marks is a text, so it has no minus sign, and it can't have
        // the code of a calendar. A section with the mark of a minute and without a different time does not round to a second.
        void AddEndOfText()
        {
            var needsTime = !section.HasTime && dateParts.Any(part => part.IsMinute && result.ToString(resultStart, result.Length - resultStart).Contains(part.Placeholder));
            if (needsTime || section.HasOnlyMarksOfDate)
                result.Append('"').Append(endOfText).Append(needsTime ? "\"d s" : "\"d");
        }
    }

    /// <summary>
    /// The patterns of the operating system that a language can select.
    /// </summary>
    private enum SystemPattern
    {
        None,
        LongDate,
        Time,
    }

    /// <summary>
    /// Get the pattern of the operating system for a language, e.g. <c>-F800</c> or <c>-x-sysdate</c> for the long date. The id of the
    /// language can have a calendar before its last four digits.
    /// </summary>
    /// <param name="text">The text between <c>[$</c> and <c>]</c>.</param>
    private static SystemPattern GetSystemPattern(ReadOnlySpan<char> text)
    {
        const int languageId = 0xFFFF;
        const int longDateId = 0xF800;
        const int timeId = 0xF400;
        var language = text[(text.IndexOf('-') is >= 0 and var hyphen ? hyphen + 1 : text.Length)..];
        if (int.TryParse(language, NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out var id))
        {
            return (id & languageId) switch
            {
                longDateId => SystemPattern.LongDate,
                timeId => SystemPattern.Time,
                _ => SystemPattern.None,
            };
        }

        return language.Equals("x-sysdate", StringComparison.OrdinalIgnoreCase) ? SystemPattern.LongDate
            : language.Equals("x-systime", StringComparison.OrdinalIgnoreCase) ? SystemPattern.Time
            : SystemPattern.None;
    }

    /// <summary>
    /// Has the denominator only digits, and one of them from 1 to 9?
    /// </summary>
    private static bool IsFixedDenominator(ReadOnlySpan<char> text)
    {
        var end = text.IndexOfAnyExceptInRange('0', '9');
        var digits = end < 0 ? text : text[..end];
        return digits.ContainsAnyInRange('1', '9') && (end < 0 || text[end] is not ('?' or '#'));
    }

    /// <summary>
    /// Get the position of a numerator that has only digits, e.g. <c>12</c> in <c>0 12/34</c>. Without a digit from 1 to 9, the
    /// digits are placeholders.
    /// </summary>
    private static Range GetFixedNumerator(StringBuilder format)
    {
        var start = format.Length;
        var isFixed = false;
        while (start > 0 && char.IsAsciiDigit(format[start - 1]))
            isFixed |= format[--start] != '0';

        return isFixed && start > 0 && format[start - 1] == ' ' ? start..format.Length : default;
    }

    /// <summary>
    /// Prepare the format, so that the result has only the slash of the fraction. Excel shows the numerator of the format, but
    /// only if the value has a fraction. The library calculates a numerator.
    /// </summary>
    private void SetFraction(string format, int slashIndex, Range numerator)
    {
        if (format.AsSpan().Count('/') > 1)
        {
            const char firstPrivateCharacter = '\uE000';
            _literalSlash = firstPrivateCharacter;
            while (format.Contains(_literalSlash))
                _literalSlash++;

            format = $"{format[..slashIndex].Replace('/', _literalSlash)}/{format[(slashIndex + 1)..].Replace('/', _literalSlash)}";
            _format = new NumberFormat(format);
        }

        if (numerator.Equals(default))
            return;

        var start = format[..numerator.Start];
        var end = format[slashIndex..];
        _numerator = format[numerator];
        _format = new NumberFormat(start + "#" + end);
        _fractionFormat = new NumberFormat(start + "?" + end);
    }

    /// <summary>
    /// In Spanish, French, Italian and Portuguese, <c>a</c> is the letter of the year. In other languages, <c>aaa</c> is the name
    /// of the day.
    /// </summary>
    private static void AppendLetterA(StringBuilder result, ReadOnlySpan<char> token, CultureInfo culture)
    {
        if (!IsDateLetterA(token, culture))
        {
            result.Append('"').Append(token).Append('"');
            return;
        }

        var length = token.Length;
        var isYear = IsLetterAYear(culture);
        AppendSeparator(result);
        result.Append(isYear ? 'y' : 'd', isYear && length > 2 ? 4 : Math.Min(length, 4));
    }

    /// <summary>
    /// Is the token a part of a date with the letter <c>a</c>?
    /// </summary>
    internal static bool IsDateLetterA(ReadOnlySpan<char> token, CultureInfo culture)
    {
        return token[0] is 'a' or 'A' && IsRepeated(token) && (IsLetterAYear(culture) || token.Length > 2);
    }

    private static bool IsLetterAYear(CultureInfo culture) => culture.TwoLetterISOLanguageName is "es" or "fr" or "it" or "pt";

    /// <summary>
    /// End a part of a date or of a time with an empty text. Without it, the library reads the next letters as the same part, if the
    /// code removed or replaced the characters between them.
    /// </summary>
    private static void AppendSeparator(StringBuilder result)
    {
        if (result.Length > 0 && result[^1] is 'y' or 'Y' or 'm' or 'M' or 'd' or 'D' or 'h' or 'H' or 's' or 'S' or 'e' or 'E')
            result.Append("\"\"");
    }

    /// <summary>
    /// Get the length of the first token of a format. The tokens are the same in each language.
    /// </summary>
    internal static int GetTokenLength(ReadOnlySpan<char> text)
    {
        switch (text[0])
        {
            case '"':
                var quote = text[1..].IndexOf('"');
                return quote < 0 ? text.Length : quote + 2;

            case '[':
                var bracket = text.IndexOf(']');
                return bracket < 0 ? text.Length : bracket + 1;

            // The character after the sign can have two UTF-16 code units.
            case '\\' or '_' or '*':
                return text.Length > 2 && char.IsSurrogatePair(text[1], text[2]) ? 3 : Math.Min(text.Length, 2);

            case 'E' when text.Length > 1 && text[1] is '+' or '-':
                return 2;
        }

        foreach (var token in (ReadOnlySpan<string>)["General", "AM/PM", "A/P"])
        {
            if (text.StartsWith(token, StringComparison.OrdinalIgnoreCase))
                return token.Length;
        }

        var end = text.IndexOfAnyExcept(text[0]);
        return text[0] is ';' or '/' ? 1 : end < 0 ? text.Length : end;
    }

    internal static bool IsGeneral(ReadOnlySpan<char> token) => token.Equals("General", StringComparison.OrdinalIgnoreCase);

    private static bool IsRepeated(ReadOnlySpan<char> token) => token.IndexOfAnyExcept(token[0]) < 0;

    /// <summary>
    /// Is the text in the brackets a color, a condition, a currency with a language, a time or a kind of digits?
    /// </summary>
    private static bool IsValidBracket(ReadOnlySpan<char> token, TextFormatNames names)
    {
        if (token.Length < 3 || token[^1] != ']')
            return false;

        var text = token[1..^1];
        if (text[0] is '$' or '<' or '>' or '=')
            return true;

        if (IsElapsedTime(text))
            return true;

        const int maxKind = 4;
        return names.IsColor(text) || TextFormatNames.English.IsColor(text) || TextFormatNames.HasNumber(text, "DBNum", maxKind);
    }

    internal static bool IsElapsedTime(ReadOnlySpan<char> text) => text[0] is 'h' or 'H' or 'm' or 'M' or 's' or 'S' && IsRepeated(text);

    /// <summary>
    /// Is the token a part of a date in the English form of a format?
    /// </summary>
    private static bool IsDatePart(ReadOnlySpan<char> token, IReadOnlyList<LocalFormatCode.DatePart> dateParts, CultureInfo culture)
    {
        switch (token[0])
        {
            case 'y' or 'Y' or 'm' or 'M' or 'd' or 'D' or 'h' or 'H' or 's' or 'S' or 'e' or 'b' or 'B':
                return true;

            case 'g' or 'G':
                return !IsGeneral(token);

            // AM/PM and A/P are parts of a time.
            case 'a' or 'A':
                return !IsRepeated(token) || IsDateLetterA(token, culture);

            case >= '\u0080':
                foreach (var part in dateParts)
                {
                    if (part.Placeholder == token[0])
                        return true;
                }

                return false;

            default:
                return false;
        }
    }

    internal static bool IsCondition(ReadOnlySpan<char> token) => token.Length > 1 && token[1] is '<' or '>' or '=';

    /// <summary>
    /// Read a condition in brackets. Excel reads the longest number after the sign, and it ignores the other characters. The
    /// number is 0, if there are no digits. It has the limits of a number in a text.
    /// </summary>
    /// <param name="token">The condition, e.g. <c>[&gt;1.5]</c>.</param>
    /// <param name="decimalSeparator">The decimal separator of the number.</param>
    /// <returns>
    /// The condition in the form that the library reads. It is null if the exponent has no digits or the number is too large.
    /// </returns>
    internal static string? ReadCondition(ReadOnlySpan<char> token, char decimalSeparator)
    {
        var text = token[1..].TrimEnd(']');
        var signLength = text.StartsWith("<=") || text.StartsWith("<>") || text.StartsWith(">=") ? 2 : 1;
        var number = text[signLength..].TrimStart(' ');
        var start = !number.IsEmpty && number[0] is '-' or '+' ? 1 : 0;
        var end = SkipDigits(number, start);
        var digits = end - start;
        if (end < number.Length && number[end] == decimalSeparator)
        {
            var fractionEnd = SkipDigits(number, end + 1);
            digits += fractionEnd - end - 1;
            end = fractionEnd;
        }

        if (digits == 0)
            return $"[{text[..signLength]}0]";

        if (end < number.Length && number[end] is 'e' or 'E')
        {
            var exponent = end + 1;
            if (exponent < number.Length && number[exponent] is '-' or '+')
                exponent++;

            end = SkipDigits(number, exponent);
            if (end == exponent)
                return null;
        }

        var digitText = number[..end].ToString().Replace(decimalSeparator, '.').ToCharArray();
        ScalarValue.CutDigits(digitText);
        var parsed = double.Parse(digitText, NumberStyles.Float, CultureInfo.InvariantCulture);
        return ScalarValue.LimitNumber(parsed, digitText).TryPickT0(out var limited, out _)
            ? string.Create(CultureInfo.InvariantCulture, $"[{text[..signLength]}{limited}]")
            : null;

        static int SkipDigits(ReadOnlySpan<char> number, int index)
        {
            while (index < number.Length && char.IsAsciiDigit(number[index]))
                index++;

            return index;
        }
    }

    /// <summary>
    /// A full-width digit, letter, separator or percent sign has the meaning of the ASCII character.
    /// </summary>
    internal static ReadOnlySpan<char> ToAscii(ReadOnlySpan<char> token)
    {
        const int distance = '\uFF01' - '!';
        var isFullWidth = token[0] is '\uFF10' or '\uFF03' or '\uFF1F' or '\uFF0C' or '\uFF0E' or '\uFF05' or (>= '\uFF21' and <= '\uFF3A') or (>= '\uFF41' and <= '\uFF5A');
        return isFullWidth ? new string((char)(token[0] - distance), token.Length) : token;
    }

    /// <summary>
    /// Does the character have the width of two half-width characters?
    /// </summary>
    private static bool IsWide(char c) => c is >= '\u1100' and <= '\u115F' or >= '\u2E80' and <= '\uA4CF' or >= '\uAC00' and <= '\uD7A3' or
        >= '\uF900' and <= '\uFAFF' or >= '\uFE30' and <= '\uFE6F' or >= '\uFF01' and <= '\uFF60';
}
