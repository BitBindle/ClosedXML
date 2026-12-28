using System;
using System.Globalization;
using System.Text.RegularExpressions;

namespace ClosedXML.Excel.CalcEngine;

/// <summary>
/// Write a text of an East Asian language, or a text with digits of a different script, in ASCII. The other parsers read only this
/// form. Examples are <c>２５％</c>, <c>8時30分</c> and <c>令和6年4月1日</c>.
/// </summary>
internal static partial class LocalNumberText
{
    private const char WideSpace = '\u3000';
    private const char FirstWide = '\uFF01';
    private const char LastWide = '\uFF5E';
    private const char LastAscii = '\u007F';

    /// <summary>
    /// The first letters and the names of the Japanese eras, and the year before the first year of each era.
    /// </summary>
    private static readonly (char Letter, string Name, int YearBefore)[] Eras =
    [
        ('M', "明治", 1867),
        ('T', "大正", 1911),
        ('S', "昭和", 1925),
        ('H', "平成", 1988),
        ('R', "令和", 2018),
    ];

    /// <summary>
    /// Does Excel read the full-width characters of a number in the language? These are Chinese, Japanese and Korean.
    /// </summary>
    internal static bool IsEastAsian(CultureInfo culture) => culture.TwoLetterISOLanguageName is "ja" or "ko" or "zh";

    /// <summary>
    /// Replace the characters that Excel reads as an ASCII character. In each language, these are the digits of other scripts, the
    /// full-width letters of <c>AM</c> and <c>PM</c>, and full-width spaces at the end. The East Asian languages also have the
    /// other full-width characters. The recorded results of Excel have a space at the end only after a time.
    /// </summary>
    /// <returns>The changed text, or <paramref name="text"/> without a copy if it has no such character.</returns>
    internal static string ToAscii(string text, CultureInfo culture)
    {
        // The most frequent text has only ASCII characters.
        if (!text.AsSpan().ContainsAnyExceptInRange('\0', LastAscii))
            return text;

        var isEastAsian = IsEastAsian(culture);
        var end = text.AsSpan().TrimEnd([WideSpace, ' ']).Length;
        for (var i = 0; i < text.Length; ++i)
        {
            if (GetAscii(text[i], isEastAsian || i >= end) != text[i])
            {
                return string.Create(text.Length, (text, isEastAsian, end), static (buffer, state) =>
                {
                    for (var j = 0; j < buffer.Length; ++j)
                        buffer[j] = GetAscii(state.text[j], state.isEastAsian || j >= state.end);
                });
            }
        }

        return text;

        static char GetAscii(char c, bool isWideAllowed) => c switch
        {
            <= LastAscii => c,
            WideSpace => isWideAllowed ? ' ' : c,
            'Ａ' or 'Ｐ' or 'Ｍ' or 'ａ' or 'ｐ' or 'ｍ' => ToNarrow(c),
            >= FirstWide and <= LastWide => isWideAllowed ? ToNarrow(c) : c,
            '￥' => isWideAllowed ? '¥' : c,
            '￦' => isWideAllowed ? '₩' : c,
            _ => IsDigit(c) ? (char)('0' + CharUnicodeInfo.GetDigitValue(c)) : c
        };

        // Excel reads the Ethiopic digits, but not the ones of N'Ko.
        static bool IsDigit(char c) => char.IsDigit(c) ? c is not (>= '\u07C0' and <= '\u07C9') : c is >= '\u1369' and <= '\u1371';

        static char ToNarrow(char c) => (char)(c - FirstWide + '!');
    }

    /// <summary>
    /// Can the text be a date or a time? Excel ignores a full-width space at the end, but not at the start.
    /// Between the parts of a text, only the East Asian languages accept a full-width space. Excel does not ignore a tab or an end
    /// of a line, but .NET does.
    /// </summary>
    internal static bool HasDateSpaces(ReadOnlySpan<char> text, CultureInfo culture)
    {
        if (text.TrimStart(' ') is [WideSpace, ..])
            return false;

        if (text.ContainsAnyInRange('\t', '\r'))
            return false;

        return !text.Trim(" \u3000").Contains(WideSpace) || IsEastAsian(culture);
    }

    /// <summary>
    /// Write a date or a time with words for its parts, or a date with a Japanese era, with the separators that each language has.
    /// </summary>
    /// <returns>The changed text, or <paramref name="text"/> if it has a different form.</returns>
    internal static string ReplaceWords(string text, CultureInfo culture, TimeProvider timeProvider)
    {
        switch (culture.TwoLetterISOLanguageName)
        {
            case "ja":
                return ReplaceEra(ReplaceTime(ReplaceMonthAndDay(text), JapaneseTimeRegex()));
            case "ko":
                return ReplaceTime(text, KoreanTimeRegex());
            case "zh":
                // The simplified and the traditional characters have different rules.
                return IsTraditional(culture) ? ReplaceTime(text, JapaneseTimeRegex()) : ReplaceMonthAndDay(text);
            default:
                return text;
        }

        // The year is first, so the date does not depend on the order of the culture.
        string ReplaceMonthAndDay(string text) => text.Contains('月')
            ? MonthAndDayRegex().Replace(text, match => string.Create(CultureInfo.InvariantCulture, $"{DateTextParser.GetClockYear(timeProvider):0000}-{match.Groups[1]}-{match.Groups[2]}"))
            : text;

        static string ReplaceTime(string text, Regex regex)
        {
            return text.AsSpan().ContainsAny('時', '시')
                ? regex.Replace(text, static match => match.Groups[3].Success ? $"{match.Groups[1]}:{match.Groups[2]}:{match.Groups[3]}" : $"{match.Groups[1]}:{match.Groups[2]}")
                : text;
        }
    }

    /// <summary>
    /// Does Chinese have the traditional characters in the culture, for example in Taiwan?
    /// </summary>
    internal static bool IsTraditional(CultureInfo culture)
    {
        return culture.Name is "zh-TW" or "zh-HK" or "zh-MO" || culture.Name.StartsWith("zh-Hant", StringComparison.Ordinal);
    }

    private static string ReplaceEra(string text)
    {
        var start = text.AsSpan().TrimStart(' ');
        if (start.IsEmpty)
            return text;

        // The year does not need to be in the era. The text 平成32年4月30日 is the date 2020-04-30.
        foreach (var (letter, name, yearBefore) in Eras)
        {
            var hasLetter = char.ToUpperInvariant(start[0]) == letter;
            if (!hasLetter && !start.StartsWith(name, StringComparison.Ordinal))
                continue;

            var match = (hasLetter ? EraLetterRegex() : EraNameRegex()).Match(text);
            return match.Success
                ? string.Create(CultureInfo.InvariantCulture, $"{yearBefore + int.Parse(match.Groups["year"].ValueSpan, CultureInfo.InvariantCulture)}-{match.Groups["month"]}-{match.Groups["day"]}")
                : text;
        }

        return text;
    }

    [GeneratedRegex(@"^ *([0-9]{1,2})月([0-9]{1,2})日 *$", RegexOptions.CultureInvariant)]
    private static partial Regex MonthAndDayRegex();

    [GeneratedRegex(@"^ *([01]?[0-9]|2[0-3])時 *([0-5]?[0-9])分 *(?:([0-5]?[0-9])秒)? *$", RegexOptions.CultureInvariant)]
    private static partial Regex JapaneseTimeRegex();

    [GeneratedRegex(@"^ *([01]?[0-9]|2[0-3])시 +([0-5]?[0-9])분(?: +([0-5]?[0-9])초)? *$", RegexOptions.CultureInvariant)]
    private static partial Regex KoreanTimeRegex();

    [GeneratedRegex(@"^ *(?:明治|大正|昭和|平成|令和)(?<year>0?[1-9]|[1-9][0-9])年(?<month>[0-9]{1,2})月(?<day>[0-9]{1,2})日 *$", RegexOptions.CultureInvariant)]
    private static partial Regex EraNameRegex();

    [GeneratedRegex(@"^ *[A-Za-z](?<year>0?[1-9]|[1-9][0-9])(?<separator>[./-])(?<month>[0-9]{1,2})\k<separator>(?<day>[0-9]{1,2}) *$", RegexOptions.CultureInvariant)]
    private static partial Regex EraLetterRegex();
}
