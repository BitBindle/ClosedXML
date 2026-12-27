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
    private const int MaxDecimalPlaces = 127;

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
        {
            // Excel does not use the fourth section for a text, if the section has a part of a date.
            var formattedText = _format.Format(value, culture, use1904DateSystem, _resolver);
            return _dateParts.Any(date => formattedText.Contains(date.Part.Placeholder)) ? value.ToString()! : formattedText;
        }

        // The library adds a minus sign only to digits.
        if (_isLiteral && number < 0)
            return "-" + _format.Format(-number, culture, use1904DateSystem, _resolver);

        var text = Math.Abs(number) >= maxExact
            ? FormatLargeNumber(number, culture, use1904DateSystem)
            : _format.Format(IsDate ? number : SignificantDigits.Limit(LimitSmallNumber(number)), culture, use1904DateSystem, _resolver);
        if (_isFraction)
            text = LimitFraction(text, number < 0);
        else if (number < 0 && !_hasSections && !IsDate)
            text = RemoveSignOfZero(text, culture, use1904DateSystem);

        if (_fractionFormat is not null && text.Contains('/'))
            text = ReplaceNumerator(_fractionFormat.Format(number, culture, use1904DateSystem));

        // The time of the operating system. Excel has a usual space where .NET has a narrow one in English.
        if (_showsSystemTime)
            text = text.Replace('\u202F', ' ');

        // The section that shows the number does not have each part.
        foreach (var (part, format) in _dateParts.Where(date => text.Contains(date.Part.Placeholder)))
            text = text.Replace(part.Placeholder.ToString(), FormatDatePart(part, format, Math.Abs(number), culture, use1904DateSystem), StringComparison.Ordinal);

        // For the library, a format with only these parts is a text, so it does not add a minus sign.
        if (number < 0 && _dateParts.Count > 0 && !_hasSections && !_format.IsDateTimeFormat && !_format.IsTimeSpanFormat)
            text = "-" + text;

        return _literalSlash == default ? text : text.Replace(_literalSlash, '/');
    }

    private string FormatDatePart(LocalFormatCode.DatePart part, NumberFormat format, double number, CultureInfo culture, bool use1904DateSystem)
    {
        if (!part.IsMinute)
        {
            var month = format.Format(number, culture, use1904DateSystem, _resolver);
            var end = month.IndexOf(LocalFormatCode.EndOfMonth);
            return end < 0 ? month : month[..end];
        }

        var time = format.Format(number, CultureInfo.InvariantCulture, use1904DateSystem);
        var minute = time.AsSpan(time.IndexOf(':') + 1, 2);
        return (part.Length == 1 ? minute.TrimStart('0') is { IsEmpty: false } digits ? digits : "0" : minute).ToString();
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
        var section = new Section();
        for (var i = 0; i < text.Length;)
        {
            var rest = text.AsSpan(i);
            var length = GetTokenLength(rest);
            var token = ToAscii(rest[..length]);
            switch (token[0])
            {
                case ';':
                    if (!section.IsValid)
                        return null;

                    isFormatDate |= section.HasDate;
                    hasSections = true;
                    section = new Section();
                    result.Append(';');
                    break;

                // The function does not repeat the character after * to the width of a cell.
                case '*':
                    if (length > 1 && IsWide(token[1]))
                        return null;

                    AppendSeparator(result);
                    break;

                // The library reads only one UTF-16 code unit after these signs.
                case '\\' when length > 2:
                    result.Append('"').Append(token[1..]).Append('"');
                    break;

                case '_' when length > 2:
                    result.Append("\" \"");
                    break;

                case '[':
                    if (!IsValidBracket(token, names))
                        return null;

                    section.HasElapsedTime |= IsElapsedTime(token[1..^1]);
                    section.IsJapanese |= LanguageNames.IsJapanese(token[1..^1]);
                    result.Append(token);
                    break;

                // The letter n has no meaning, but Excel does not accept it.
                case 'n' or 'N':
                    return null;

                // The era of a year. Only Japanese has one.
                case 'g' or 'G' when !IsGeneral(token):
                    section.HasDate = true;
                    if (section.IsJapanese || isJapanese)
                        result.Append(token);
                    else
                        AppendSeparator(result);

                    break;

                case 'a' or 'A' when IsRepeated(token):
                    AppendLetterA(result, ref section, token, culture);
                    break;

                case '/':
                    section.AddSlash(text, i);
                    hasFraction = true;
                    numerator = GetFixedNumerator(result);
                    hasFixedDenominator = IsFixedDenominator(text.AsSpan(i + 1).TrimStart(' '));
                    slashIndex = result.Length;
                    result.Append('/');
                    break;

                case >= '\u0080':
                    foreach (var part in dateParts)
                        section.HasDate |= part.Placeholder == token[0];

                    result.Append('"').Append(token).Append('"');
                    break;

                default:
                    if (LiteralLetters.Contains(token[0]))
                    {
                        result.Append('"').Append(token).Append('"');
                        break;
                    }

                    section.IsAfterPoint = i > 0 && text[i - 1] == '.';
                    section.IsAfterCalendar = i > 0 && text[i - 1] is 'b' or 'B' && (i == 1 || text[i - 2] is not ('b' or 'B'));
                    hasExponent |= token.Length > 1 && token[0] is 'e' or 'E' && token[1] is '+' or '-';
                    section.Add(token);
                    if (result.Length > 0 && char.ToLowerInvariant(result[^1]) == char.ToLowerInvariant(token[0]))
                        AppendSeparator(result);

                    result.Append(token);
                    break;
            }

            i += length;
        }

        if (!section.IsValid)
            return null;

        // An empty format shows the number, but Excel shows nothing for a format without a visible part, e.g. "ggg".
        if (result.Length == 0)
            result.Append("\"\"");

        var showsSignOfSmallNumber = (hasSections || hasFraction) && !hasExponent;
        var formatText = result.ToString();
        var format = new TextFormat(new NumberFormat(formatText), LanguageNames.GetResolver(text), isFormatDate || section.HasDate, !hasSections && section.IsLiteral, hasSections, showsSignOfSmallNumber);
        format._showsSystemTime = text.Contains("[$-F400]", StringComparison.OrdinalIgnoreCase);
        if (dateParts.Count > 0)
            format._dateParts = [.. dateParts.Select(part => (part, new NumberFormat(part.Format)))];

        format._isFraction = !hasSections && !format.IsDate && section.HasOneSlash;
        format._hasFixedDenominator = hasFixedDenominator;
        if (format._isFraction)
            format.SetFraction(formatText, slashIndex, numerator);

        return format;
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
    private static void AppendLetterA(StringBuilder result, ref Section section, ReadOnlySpan<char> token, CultureInfo culture)
    {
        if (!IsDateLetterA(token, culture))
        {
            result.Append('"').Append(token).Append('"');
            return;
        }

        var length = token.Length;
        var isYear = IsLetterAYear(culture);
        section.HasDate = true;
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

            case 'E' or 'e' when text.Length > 1 && text[1] is '+' or '-':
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

    private static bool IsElapsedTime(ReadOnlySpan<char> text) => text[0] is 'h' or 'H' or 'm' or 'M' or 's' or 'S' && IsRepeated(text);

    /// <summary>
    /// A full-width digit, letter, separator or percent sign has the meaning of the ASCII character.
    /// </summary>
    private static ReadOnlySpan<char> ToAscii(ReadOnlySpan<char> token)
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

    /// <summary>
    /// The parts of a section of a format that decide if the section is valid.
    /// </summary>
    private struct Section
    {
        private int _decimalPlaces;
        private bool _hasDecimalPoint;
        private bool _hasFraction;
        private bool _hasOtherSlash;
        private bool _hasPlaceholder;
        private bool _hasDigit;
        private int _slashes;
        private bool _hasText;
        private bool _hasNumberBeforeDate;
        private bool _hasDate;
        private bool _hasDatePart;

        /// <summary>
        /// Has the section a part of a date or of a time? A decimal point or a slash before the first part makes the section a number.
        /// A date after it is not valid, e.g. in <c>jj/mm</c>.
        /// </summary>
        internal bool HasDate
        {
            readonly get => _hasDate;
            set
            {
                _hasNumberBeforeDate |= value && !_hasDate && !HasElapsedTime && (_hasDecimalPoint || _slashes > 0);
                _hasDate = value;
                _hasDatePart |= value;
            }
        }

        /// <summary>
        /// Has the section the language of Japan, e.g. <c>[$-411]</c>?
        /// </summary>
        internal bool IsJapanese { get; set; }

        /// <summary>
        /// Has the section a time in brackets, e.g. <c>[h]</c>?
        /// </summary>
        internal bool HasElapsedTime { get; set; }

        /// <summary>
        /// Is the next token directly after a decimal point?
        /// </summary>
        internal bool IsAfterPoint { get; set; }

        /// <summary>
        /// Is the next token directly after one letter <c>b</c>? <c>B1</c> and <c>B2</c> select a calendar.
        /// </summary>
        internal bool IsAfterCalendar { get; set; }

        internal readonly bool HasOneSlash => _slashes == 1;

        /// <summary>
        /// Does the section show no part of the value?
        /// </summary>
        internal readonly bool IsLiteral => !_hasPlaceholder && !_hasText && !HasDate && _slashes == 0;

        /// <summary>
        /// A slash is a part of a date or of a fraction. A fraction has no decimal point, and a text has no date and no digit. A date
        /// has no digit, except the fraction of a second.
        /// </summary>
        internal readonly bool IsValid => !_hasNumberBeforeDate && !(_hasText && (HasDate || _hasDigit)) &&
            !(_hasDigit && (_hasDatePart || HasElapsedTime)) &&
            (HasDate || HasElapsedTime || (!_hasOtherSlash && !(_hasFraction && _hasDecimalPoint))) && _decimalPlaces <= MaxDecimalPlaces;

        internal void Add(ReadOnlySpan<char> token)
        {
            // The fraction of a second has at most three digits.
            const int maxSecondDigits = 3;
            var isDate = HasDate || HasElapsedTime;
            if (isDate && IsAfterPoint && token[0] == '0')
                _hasDigit |= token.Length > maxSecondDigits;
            else if (!IsAfterCalendar || token is not ("1" or "2"))
                _hasDigit |= token[0] is '#' or '?' or (>= '0' and <= '9');

            _hasPlaceholder |= token[0] is '0' or '#' or '?' or '.' || IsGeneral(token);
            switch (token[0])
            {
                case '.':
                    _hasDecimalPoint = true;
                    break;
                case '0' or '#' or '?' when _hasDecimalPoint:
                    _decimalPlaces += token.Length;
                    break;
                case '@':
                    _hasText = true;
                    break;
                case 'E' or 'e' when token.Length > 1 && token[1] is '+' or '-':
                    break;
                case 'y' or 'Y' or 'm' or 'M' or 'd' or 'D' or 'h' or 'H' or 's' or 'S' or 'e' or 'E' or 'b' or 'B':
                    HasDate = true;
                    break;

                // AM/PM and A/P are parts of a time. It is not known if Excel refuses a digit beside them, so the digit is valid.
                case 'a' or 'A':
                    var hasDatePart = _hasDatePart;
                    HasDate = true;
                    _hasDatePart = hasDatePart;
                    break;
            }
        }

        internal void AddSlash(string text, int index)
        {
            _slashes++;
            if (IsPlaceholder(text.AsSpan(0, index).TrimEnd(' '), ^1) && IsPlaceholder(text.AsSpan(index + 1).TrimStart(' '), 0))
                _hasFraction = true;
            else
                _hasOtherSlash = true;

            static bool IsPlaceholder(ReadOnlySpan<char> text, Index index) => !text.IsEmpty && text[index] is '#' or '?' or (>= '0' and <= '9');
        }
    }
}
