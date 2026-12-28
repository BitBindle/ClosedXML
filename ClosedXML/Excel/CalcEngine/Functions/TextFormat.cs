using System;
using System.Globalization;
using ExcelNumberFormat;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// A number format of a formula. <see cref="LocalFormatCode"/> writes it with the English letters and separators, and the library
/// for the number formats shows the value.
/// </summary>
internal sealed class TextFormat
{
    /// <summary>
    /// The Chinese form of <c>AM/PM</c>.
    /// </summary>
    internal const string ChineseHalfOfDay = "上午/下午";

    private readonly NumberFormat _format;
    private readonly LocaleCultureResolver? _resolver;

    private TextFormat(NumberFormat format, LocaleCultureResolver? resolver)
    {
        _format = format;
        _resolver = resolver;
    }

    /// <summary>
    /// Does the format show a part of a date or of a time? Then the number must be a valid date.
    /// </summary>
    internal bool IsDate => _format.IsDateTimeFormat || _format.IsTimeSpanFormat;

    /// <summary>
    /// Get the text of a value.
    /// </summary>
    /// <returns>The text, or null if the format can't show the value.</returns>
    internal string? Format(object value, CultureInfo culture, bool use1904DateSystem)
    {
        return _format.TryFormat(value, culture, use1904DateSystem, _resolver, out var text) ? text : null;
    }

    /// <summary>
    /// Create the format.
    /// </summary>
    /// <param name="text">The text of the format.</param>
    /// <param name="culture">The culture of the format. The names, the letters of a date and the separators depend on it.</param>
    /// <returns>The format, or null if Excel does not accept the text.</returns>
    internal static TextFormat? TryCreate(string text, CultureInfo culture)
    {
        if (LocalFormatCode.Read(text, culture) is not var (code, letters))
            return null;

        var format = new NumberFormat(code, letters);
        return format.IsValid ? new TextFormat(format, LanguageNames.GetResolver(code)) : null;
    }

    /// <summary>
    /// Is the token a part of a date with the letter <c>a</c>?
    /// </summary>
    internal static bool IsDateLetterA(ReadOnlySpan<char> token, CultureInfo culture)
    {
        return token[0] is 'a' or 'A' && IsRepeated(token) && (IsLetterAYear(culture) || token.Length > 2);
    }

    internal static bool IsLetterAYear(CultureInfo culture) => culture.TwoLetterISOLanguageName is "es" or "fr" or "it" or "pt";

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

        foreach (var token in (ReadOnlySpan<string>)["General", "AM/PM", "A/P", ChineseHalfOfDay])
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
    internal static bool IsWide(char c) => c is >= '\u1100' and <= '\u115F' or >= '\u2E80' and <= '\uA4CF' or >= '\uAC00' and <= '\uD7A3' or
        >= '\uF900' and <= '\uFAFF' or >= '\uFE30' and <= '\uFE6F' or >= '\uFF01' and <= '\uFF60';
}
