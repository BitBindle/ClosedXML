using System;
using System.Collections.Frozen;
using System.Collections.Generic;
using System.Globalization;
using System.Text;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// The format of <c>TEXT</c> as a language writes it. Excel reads the letters and the separators of the language, e.g.
/// <c>TT.MM.JJJJ</c> and <c>0,00</c> in German. This class writes the format with the English letters and separators.
/// </summary>
/// <remarks>
/// The project DnaCalc has recorded results of Excel for German, French, Turkish, Japanese and English. The letters of the other
/// languages are from the documentation of Microsoft for <c>TEXT</c>, as this project has them. The file
/// <c>THIRD-PARTY-NOTICES.md</c> has its license.
/// </remarks>
internal sealed class LocalFormatCode
{
    /// <summary>
    /// The mark in <see cref="Letters"/> for a letter that is always the month. The English letter <c>m</c> is the minute beside an
    /// hour or a second.
    /// </summary>
    private const char Month = 'M';

    /// <summary>
    /// The mark in <see cref="Letters"/> for a letter that is always the minute.
    /// </summary>
    private const char Minute = 'N';

    /// <summary>
    /// The start of the marks <c>[$-F800]</c> for the long date and <c>[$-F400]</c> for the time of the operating system.
    /// </summary>
    private const string SystemLanguage = "[$-F";

    /// <summary>
    /// The end of a month in the format of a <see cref="DatePart"/>. The characters after it are not a part of the result.
    /// </summary>
    internal const char EndOfMonth = '\uF8FF';

    /// <summary>
    /// The letters of a language and the English letters for them. A lower case letter is also for the upper case letter, if the
    /// upper case letter is not in the list. The letter <c>a</c> of the year in Spanish, French, Italian and Portuguese is not in
    /// the list, because <see cref="TextFormat"/> reads it.
    /// </summary>
    private static readonly FrozenDictionary<string, (string Local, string English)> Letters = new Dictionary<string, (string, string)>
    {
        ["cs"] = ("dmrhs", "dmyhs"),
        ["da"] = ("dmåts", "dmyhs"),
        ["de"] = ("tMmjhs", "dmNyhs"),
        ["es"] = ("dmhs", "dmhs"),
        ["fi"] = ("pkvthms", "dMyhhNs"),
        ["fr"] = ("jmhs", "dmhs"),
        ["hu"] = ("néhópm", "dyMhNs"),
        ["it"] = ("gmhs", "dmhs"),
        ["nb"] = ("dmåts", "dmyhs"),
        ["nl"] = ("dmjus", "dmyhs"),
        ["nn"] = ("dmåts", "dmyhs"),
        ["pl"] = ("dmrgs", "dmyhs"),
        ["pt"] = ("dmhs", "dmhs"),
        ["ru"] = ("дмгчс", "dmyhs"),
        ["sv"] = ("dmåths", "dmyhhs"),
        ["tr"] = ("gaysdn", "dMyhNs"),
    }.ToFrozenDictionary();

    /// <summary>
    /// The letters of a language without an entry, e.g. English and Japanese.
    /// </summary>
    private static readonly (string Local, string English) EnglishLetters = ("dmyhs", "dmyhs");

    private readonly string _text;
    private readonly CultureInfo _culture;
    private readonly TextFormatNames _names;
    private readonly (string Local, string English) _letters;
    private readonly char _decimalSeparator;
    private readonly char _groupSeparator;

    /// <summary>
    /// Is the slash between two parts of a date the date separator? If not, Excel writes a slash.
    /// </summary>
    private readonly bool _hasDateSlash;
    private readonly StringBuilder _result;
    private readonly List<DatePart> _parts = [];
    private char _placeholder = '\uE000';

    private LocalFormatCode(string text, CultureInfo culture, TextFormatNames names, (string Local, string English) letters)
    {
        _text = text;
        _culture = culture;
        _names = names;
        _letters = letters;
        (_decimalSeparator, _groupSeparator) = GetSeparators(culture);
        _hasDateSlash = !Letters.ContainsKey(culture.TwoLetterISOLanguageName) || culture.DateTimeFormat.DateSeparator == "/";
        _result = new StringBuilder(text.Length + 8);
    }

    /// <summary>
    /// Write the format with the English letters and separators.
    /// </summary>
    /// <returns>
    /// The English format and the parts of a date that the library for number formats can't show. It is null if Excel does not
    /// accept the format.
    /// </returns>
    internal static (string Text, IReadOnlyList<DatePart> Parts)? Read(string text, CultureInfo culture)
    {
        var names = TextFormatNames.Get(culture);
        var letters = GetLetters(culture);
        if (letters == EnglishLetters && names == TextFormatNames.English && GetSeparators(culture) is ('.', ',') && !text.Contains(SystemLanguage, StringComparison.OrdinalIgnoreCase))
            return (text, []);

        var code = new LocalFormatCode(text, culture, names, letters);
        for (var start = 0; start < text.Length;)
        {
            var end = start;
            while (end < text.Length && text[end] != ';')
                end += code.GetTokenLength(text.AsSpan(end));

            if (!code.TryAddSection(text.AsSpan(start, end - start)))
                return null;

            if (end < text.Length)
                code._result.Append(';');

            start = end + 1;
        }

        return (code._result.ToString(), code._parts);
    }

    private static (string Local, string English) GetLetters(CultureInfo culture)
    {
        // It is not known if the other countries with Spanish have the letter a or the letter y, so both are valid.
        var language = culture.TwoLetterISOLanguageName;
        var hasBothLetters = language == "es" && culture.Name is not ("es" or "es-ES" or "es-MX");
        return !hasBothLetters && Letters.TryGetValue(language, out var letters) ? letters : EnglishLetters;
    }

    private static (char DecimalSeparator, char GroupSeparator) GetSeparators(CultureInfo culture)
    {
        // For some languages, e.g. Arabic, .NET has separators that the settings of Windows do not have.
        var format = culture.NumberFormat;
        return format.NumberDecimalSeparator[0] is '.' or ','
            ? (format.NumberDecimalSeparator[0], format.NumberGroupSeparator is [var groupSeparator, ..] ? groupSeparator : default)
            : ('.', ',');
    }

    private bool TryAddSection(ReadOnlySpan<char> section)
    {
        var (isDate, hasSlash, hasText) = GetKind(section);
        var hasPart = false;
        var hasLetter = false;
        var hasTime = false;
        var fractionDigits = 0;
        var firstPart = _parts.Count;
        var start = _result.Length;
        var language = "";
        var condition = "";
        for (int i = 0, length; i < section.Length; i += length)
        {
            length = GetTokenLength(section[i..]);
            var token = section.Slice(i, length);
            var isPart = IsDatePart(token);
            hasPart |= isPart;
            hasLetter |= isPart && GetLetter(token[0]) is not (Month or Minute);
            if (IsGeneral(token))
            {
                _result.Append(TextFormatNames.English.General);
            }
            else if (token[0] == '[')
            {
                if (token.StartsWith("[$"))
                    language = token.ToString();

                hasTime |= isPart;
                var position = _result.Length;
                if (!TryAddBracket(token))
                    return false;

                if (TextFormat.IsCondition(token))
                    condition = _result.ToString(position, _result.Length - position);
            }
            else if (IsSign(token))
            {
                _result.Append(token);
            }
            else if (GetLetter(token[0]) is { } letter)
            {
                hasTime |= letter is 'h' or 's' or Minute;
                if (letter is Month or Minute)
                    AddPart(letter, length);
                else
                    _result.Append(letter, length);
            }
            else if (token[0] is 'n' or 'N')
            {
                // The letter n has no meaning, but Excel does not accept it.
                return false;
            }
            else if (EnglishLetters.Local.Contains(char.ToLowerInvariant(token[0])) || (token[0] == '/' && hasPart && !_hasDateSlash))
            {
                AddText(token);
            }
            else if (IsSeparator(token[0]))
            {
                var rest = section[(i + length)..];
                if (!isDate)
                {
                    if (hasText)
                        AddText(token);
                    else if (!TryAddNumberSeparator(token, section[..i], rest, hasSlash))
                        return false;
                }
                else if (token[0] == _decimalSeparator && !hasPart)
                {
                    // The decimal separator starts a number, so a date after it is not valid.
                    return false;
                }
                else if (token[0] == _decimalSeparator && hasLetter && rest.StartsWith('0'))
                {
                    var digits = rest.IndexOfAnyExcept('0');
                    fractionDigits = Math.Max(fractionDigits, digits < 0 ? rest.Length : digits);
                    _result.Append('.', length);
                }
                else
                {
                    AddText(token);
                }
            }
            else
            {
                _result.Append(token);
            }
        }

        // Excel shows the long date or the time of the operating system in place of a section for a number.
        var isLongDate = language.Equals("[$-F800]", StringComparison.OrdinalIgnoreCase);
        if (!hasText && (isLongDate || language.Equals("[$-F400]", StringComparison.OrdinalIgnoreCase)))
        {
            _parts.RemoveRange(firstPart, _parts.Count - firstPart);
            _result.Length = start;
            _result.Append(condition).Append(language).Append(isLongDate ? "yyyy" : "h:mm:ss");
            return true;
        }

        if (firstPart == _parts.Count)
            return true;

        // The library rounds a time to the digits of the second, so each part needs the same digits. A time that rounds to midnight
        // is on the next day. The month does not need the symbol of a currency before the language.
        var time = fractionDigits == 0 ? "h:mm:ss" : "h:mm:ss." + new string('0', fractionDigits);
        var languageStart = language.IndexOf('-');
        var monthStart = languageStart < 0 ? string.Empty : "[$" + language[languageStart..];
        var monthEnd = hasTime ? $"\"{EndOfMonth}\"{time}" : string.Empty;
        for (var i = firstPart; i < _parts.Count; ++i)
            _parts[i] = _parts[i] with { Format = _parts[i].IsMinute ? time : monthStart + _parts[i].Format + monthEnd };

        return true;
    }

    /// <summary>
    /// Has the section a part of a date, a slash and the text of the value?
    /// </summary>
    private (bool IsDate, bool HasSlash, bool HasText) GetKind(ReadOnlySpan<char> section)
    {
        var isDate = false;
        var hasSlash = false;
        var hasText = false;
        for (int i = 0, length; i < section.Length; i += length)
        {
            length = GetTokenLength(section[i..]);
            var token = section.Slice(i, length);
            hasSlash |= token[0] == '/';
            hasText |= token[0] == '@';
            isDate |= IsDatePart(token);
        }

        return (isDate, hasSlash, hasText);
    }

    /// <summary>
    /// Is the token a part of a date or of a time? The letters <c>b</c> and <c>e</c> are a year in each language, and <c>g</c> is an
    /// era if it has no other meaning.
    /// </summary>
    private bool IsDatePart(ReadOnlySpan<char> token)
    {
        if (token[0] == '[')
            return GetElapsedLetter(token) is not null;

        if (IsGeneral(token) || IsSign(token))
            return false;

        return GetLetter(token[0]) is not null || token[0] is 'b' or 'B' or 'e' or 'E' or 'g' or 'G' || TextFormat.IsDateLetterA(token, _culture);
    }

    private int GetTokenLength(ReadOnlySpan<char> text)
    {
        if (_names.General is { } general && text.StartsWith(general, StringComparison.OrdinalIgnoreCase))
            return general.Length;

        var length = TextFormat.GetTokenLength(text);
        return _names.RefusesEnglishGeneral && TextFormat.IsGeneral(text[..length]) ? 1 : length;
    }

    private bool IsGeneral(ReadOnlySpan<char> token) => token.Equals(_names.General, StringComparison.OrdinalIgnoreCase) || TextFormat.IsGeneral(token);

    /// <summary>
    /// Has the token the same meaning in each language? It is a text, a character after a sign, <c>AM/PM</c> or an exponent.
    /// </summary>
    private static bool IsSign(ReadOnlySpan<char> token)
    {
        return token[0] is '"' or '\\' or '_' or '*' || (token.Length > 1 && token[1] is '/' or 'M' or 'm' or '+' or '-' && token[0] != token[1]);
    }

    private char? GetLetter(char local)
    {
        var index = _letters.Local.IndexOf(local);
        if (index < 0)
            index = _letters.Local.IndexOf(char.ToLowerInvariant(local));

        return index < 0 ? null : _letters.English[index];
    }

    /// <summary>
    /// Get the letter of an elapsed time, e.g. <c>[h]</c>. It is not recorded if the English letters are
    /// valid in each language. ClosedXML accepts them.
    /// </summary>
    private char? GetElapsedLetter(ReadOnlySpan<char> token)
    {
        if (token.Length < 3 || token[^1] != ']' || token[1..^1].IndexOfAnyExcept(token[1]) >= 0)
            return null;

        return GetLetter(token[1]) switch
        {
            'h' => 'h',
            'm' or Minute => 'm',
            's' => 's',
            _ => token[1] is 'h' or 'H' or 'm' or 'M' or 's' or 'S' ? token[1] : null,
        };
    }

    /// <summary>
    /// Add a text in brackets. A condition can have an exponent without digits, and then it is not valid.
    /// </summary>
    private bool TryAddBracket(ReadOnlySpan<char> token)
    {
        if (GetElapsedLetter(token) is { } letter)
        {
            _result.Append('[').Append(letter, token.Length - 2).Append(']');
            return true;
        }

        // The number of a condition has the decimal separator of the language, e.g. [>1,5].
        if (!TextFormat.IsCondition(token))
        {
            _result.Append(token);
            return true;
        }

        var condition = TextFormat.ReadCondition(token, _decimalSeparator);
        _result.Append(condition);
        return condition is not null;
    }

    private void AddPart(char letter, int length)
    {
        while (_text.Contains(_placeholder))
            _placeholder++;

        // The format of a minute depends on the parts after it.
        const int maxDigits = 2;
        var isMinute = letter == Minute;
        _parts.Add(new DatePart(_placeholder, isMinute, isMinute ? Math.Min(length, maxDigits) : length, new string('m', length)));
        _result.Append(_placeholder++);
    }

    private void AddText(ReadOnlySpan<char> token) => _result.Append('"').Append(token).Append('"');

    private bool IsSeparator(char c) => c is '.' or ',' || c == _decimalSeparator || c == _groupSeparator || IsGroupSpace(c);

    /// <summary>
    /// Add a decimal separator or a group separator of a number.
    /// </summary>
    /// <returns><c>false</c> if the separator is not valid.</returns>
    private bool TryAddNumberSeparator(ReadOnlySpan<char> token, ReadOnlySpan<char> before, ReadOnlySpan<char> after, bool isFraction)
    {
        if (token[0] == _decimalSeparator)
        {
            _result.Append('.', token.Length);
        }
        else if (IsGroupSpace(token[0]))
        {
            // A space after a digit has the function of the comma in English. So a space after the last digit divides the number by
            // 1000, and a fraction with a space after the whole number is not valid. A space between a digit and a text has no
            // effect, if there are more digits after the text. In other places, a space is a text.
            if (before.IsEmpty || !(before[^1] == _decimalSeparator || before[^1] is '#' or '?' or (>= '0' and <= '9')))
                AddText(token);
            else if (isFraction)
                return false;
            else if (!HasTextBeforeDigit(after))
                _result.Append(',', token.Length);
        }
        else if (token[0] == _groupSeparator && (before.IndexOfAny('#', '0', '?') >= 0 || after.IndexOfAny('#', '0', '?') >= 0))
        {
            _result.Append(',', token.Length);
        }
        else
        {
            AddText(token);
        }

        return true;
    }

    /// <summary>
    /// Has the rest of a section a text at its start and a digit or a decimal separator after the text?
    /// </summary>
    private bool HasTextBeforeDigit(ReadOnlySpan<char> rest)
    {
        for (int i = 0, length; i < rest.Length; i += length)
        {
            length = GetTokenLength(rest[i..]);
            if (rest[i] == _decimalSeparator || rest[i] is '#' or '?' or (>= '0' and <= '9'))
                return i > 0;
        }

        return false;
    }

    /// <summary>
    /// Is the character the space that separates groups of digits? Excel uses the usual space, also if the settings of Windows have
    /// a no-break space.
    /// </summary>
    private bool IsGroupSpace(char c) => c == ' ' && _groupSeparator is ' ' or '\u00A0' or '\u202F';

    /// <summary>
    /// A part of a date that the library for number formats can't show. For the library, the letter <c>m</c> beside an hour is
    /// always the minute, and in other places it is always the month.
    /// </summary>
    /// <param name="Placeholder">The character in the format at the place of the part.</param>
    /// <param name="IsMinute">Is the part the minute? If not, it is the month.</param>
    /// <param name="Length">The number of letters.</param>
    /// <param name="Format">
    /// The English format that has the part. The minute is after the first colon. The month is before <see cref="EndOfMonth"/>.
    /// </param>
    internal sealed record DatePart(char Placeholder, bool IsMinute, int Length, string Format);
}
