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
    /// The mark before and after the part in the format of a <see cref="DatePart"/>. The other characters are not a part of the
    /// result.
    /// </summary>
    internal const char PartMark = '\uF8FF';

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
        if (letters == EnglishLetters && names == TextFormatNames.English && GetSeparators(culture) is ('.', ','))
            return (text, []);

        text = ReplaceFullWidth(text);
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

    /// <summary>
    /// Replace the full-width characters that have a meaning, e.g. <c>０</c>, with the ASCII characters.
    /// </summary>
    private static string ReplaceFullWidth(string text)
    {
        if (text.AsSpan().IndexOfAnyInRange('\uFF01', '\uFF5E') < 0)
            return text;

        var result = new StringBuilder(text.Length);
        for (int i = 0, length; i < text.Length; i += length)
        {
            var rest = text.AsSpan(i);
            length = TextFormat.GetTokenLength(rest);
            result.Append(TextFormat.ToAscii(rest[..length]));
        }

        return result.ToString();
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
            ? (format.NumberDecimalSeparator[0], GetGroupSeparator(format.NumberGroupSeparator))
            : ('.', ',');

        // If the settings of Windows have a no-break space, Excel uses the usual space. A no-break space in the format is a text.
        static char GetGroupSeparator(string separator) => separator.Length == 0 ? default : separator[0] == '\u00A0' ? ' ' : separator[0];
    }

    private bool TryAddSection(ReadOnlySpan<char> section)
    {
        // A longer m is the name of a month.
        const int maxMinuteLetters = 2;
        var (isDate, hasSlash, hasText, hasPlaceholder, hasMinute) = GetKind(section);
        var calendar = string.Empty;
        var isStart = true;
        var isAfterDigit = false;
        var hasPart = false;
        var previousLetter = default(char?);
        var hasLetter = false;
        var hasTime = false;
        var elapsedTime = default(char?);
        var hasMinutePart = false;
        var hasElapsedMinute = false;
        var fractionDigits = 0;
        var firstPart = _parts.Count;
        var language = "";
        for (int i = 0, length; i < section.Length; i += length)
        {
            length = GetTokenLength(section[i..]);
            var token = section.Slice(i, length);
            var isPart = IsDatePart(token);
            hasPart |= isPart;
            if (isStart && token is "b" or "B" && section[i..].Length > length && section[i + length] is '1' or '2')
            {
                // The code of a calendar, e.g. B2, is also for the parts that have a separate format.
                length++;
                token = section.Slice(i, length);
                calendar += token.ToString();
                _result.Append(token);
                continue;
            }

            isStart &= token[0] == '[';
            hasLetter |= isPart && GetPartLetter(token) is not (Month or Minute);
            if (IsGeneral(token))
            {
                _result.Append(TextFormatNames.English.General);
            }
            else if (token[0] == '[')
            {
                if (token.StartsWith("[$"))
                    language = token.ToString();

                hasTime |= isPart;
                elapsedTime ??= GetElapsedLetter(token);

                // Excel does not accept a minute before an elapsed time with an equal or a smaller unit.
                if (hasMinutePart && GetElapsedLetter(token) is 'm' or 's')
                    return false;

                if (!TryAddBracket(token))
                    return false;
            }
            else if (IsSign(token))
            {
                _result.Append(token);
            }
            else if (GetLetter(token[0]) is { } letter)
            {
                hasTime |= letter is 'h' or 's' or Minute;
                if (letter == Minute && !hasElapsedMinute && length <= maxMinuteLetters && elapsedTime is 'h' or 's')
                {
                    // The library reads the first m after these brackets as the minute, and it can show the elapsed minutes.
                    _result.Append('m', length);
                    hasElapsedMinute = true;
                }
                else if (letter is Month or Minute)
                {
                    AddPart(letter, length);
                    hasMinutePart |= letter == Minute;
                }
                else if (letter == 'm' && length <= maxMinuteLetters && hasMinute)
                    AddPart(previousLetter == 'h' || GetNextPartLetter(section[(i + length)..]) == 's' ? Minute : Month, length);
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
                    // A section has the parts of a number or the text of the value.
                    if (hasText && token[0] == _decimalSeparator)
                        return false;

                    if (hasText)
                        AddText(token);
                    else if (!TryAddNumberSeparator(token, isAfterDigit && hasPlaceholder, rest, hasSlash))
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

            isAfterDigit = IsDigit(token[0]);
            if (isPart)
                previousLetter = GetPartLetter(token);
        }

        if (firstPart == _parts.Count)
            return true;

        // The library rounds a time to the digits of the second, so each part needs the same digits. A time that rounds to midnight
        // is on the next day. For the library, an m after an hour is the minute. A part does not need the symbol of a currency
        // before the language.
        var second = fractionDigits == 0 ? "s" : "s." + new string('0', fractionDigits);
        var monthEnd = hasTime || fractionDigits > 0 ? "h " + second : string.Empty;
        var languageStart = language.IndexOf('-');
        language = languageStart < 0 ? string.Empty : "[$" + language[languageStart..];
        for (var i = firstPart; i < _parts.Count; ++i)
        {
            var (start, end) = _parts[i].IsMinute ? (language + "h", second) : (language + calendar, monthEnd);
            _parts[i] = _parts[i] with { Format = $"{start}\"{PartMark}\"{_parts[i].Format}\"{PartMark}\"{end}" };
        }

        return true;
    }

    /// <summary>
    /// Get the letter of the first part of a date in the rest of a section. An <c>m</c> after an hour or before a second is the
    /// minute. The library does not see a different letter for the minute between them, so this class selects the part.
    /// </summary>
    private char? GetNextPartLetter(ReadOnlySpan<char> rest)
    {
        for (int i = 0, length; i < rest.Length; i += length)
        {
            length = GetTokenLength(rest[i..]);
            var token = rest.Slice(i, length);
            if (IsDatePart(token))
                return GetPartLetter(token);
        }

        return null;
    }

    /// <summary>
    /// Has the section a part of a date, a slash, the text of the value and a placeholder for a digit? Has it a separate letter
    /// for the minute?
    /// </summary>
    private (bool IsDate, bool HasSlash, bool HasText, bool HasPlaceholder, bool HasMinute) GetKind(ReadOnlySpan<char> section)
    {
        var isDate = false;
        var hasSlash = false;
        var hasText = false;
        var hasPlaceholder = false;
        var hasMinute = false;
        for (int i = 0, length; i < section.Length; i += length)
        {
            length = GetTokenLength(section[i..]);
            var token = section.Slice(i, length);
            hasSlash |= token[0] == '/';
            hasText |= token[0] == '@';
            hasPlaceholder |= token[0] is '#' or '0' or '?';
            var isPart = IsDatePart(token);
            isDate |= isPart;
            hasMinute |= isPart && GetPartLetter(token) == Minute;
        }

        return (isDate, hasSlash, hasText, hasPlaceholder, hasMinute);
    }

    /// <summary>
    /// Is the token a part of a date or of a time? The letters <c>b</c> and <c>e</c> are a year in each language, and <c>g</c> is an
    /// era if it has no other meaning.
    /// </summary>
    private bool IsDatePart(ReadOnlySpan<char> token)
    {
        if (token[0] == '[')
            return GetElapsedLetter(token) is not null;

        if (IsGeneral(token))
            return false;

        if (IsSign(token))
            return IsHalfOfDay(token);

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
        return token[0] is '"' or '\\' or '_' or '*' || token is TextFormat.ChineseHalfOfDay || (token.Length > 1 && token[1] is '/' or 'M' or 'm' or '+' or '-' && token[0] != token[1]);
    }

    /// <summary>
    /// Is the token <c>AM/PM</c> or <c>A/P</c>? These parts are the same in each language.
    /// </summary>
    private static bool IsHalfOfDay(ReadOnlySpan<char> token) => token is TextFormat.ChineseHalfOfDay || (token.Length > 1 && token[0] is 'a' or 'A' && token[^1] is 'm' or 'M' or 'p' or 'P');

    /// <summary>
    /// Get the English letter for a part of a date or of a time. It is null for a part with the same meaning in each language.
    /// </summary>
    private char? GetPartLetter(ReadOnlySpan<char> token)
    {
        if (token[0] == '[')
            return GetElapsedLetter(token);

        return IsSign(token) ? null : GetLetter(token[0]);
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
        if (token[^1] != ']')
            return false;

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

        // The minute has no name. The complete format of a part depends on the parts after it.
        const int maxDigits = 2;
        var isMinute = letter == Minute;
        _parts.Add(new DatePart(_placeholder, isMinute, new string('m', isMinute ? Math.Min(length, maxDigits) : length)));
        _result.Append(_placeholder++);
    }

    /// <summary>
    /// Add a text. Excel writes several group separators as one.
    /// </summary>
    private void AddText(ReadOnlySpan<char> token)
    {
        var text = token[0] == _groupSeparator || IsGroupSpace(token[0]) ? token[..1] : token;
        _result.Append('"').Append(text).Append('"');
    }

    private bool IsSeparator(char c) => c is '.' or ',' || c == _decimalSeparator || c == _groupSeparator || IsGroupSpace(c);

    private bool IsDigit(char c) => c == _decimalSeparator || c is '#' or '?' or (>= '0' and <= '9');

    /// <summary>
    /// Add a decimal separator or a group separator of a number. A group separator after a digit has the function of the comma in
    /// English. So after the last digit, it divides the number by 1000. Between a digit and a text, it has no effect if there are
    /// more digits after the text. In other places, it is a text.
    /// </summary>
    /// <param name="token">One or more separators.</param>
    /// <param name="isAfterDigit">Is the character before the separator a digit or a decimal separator?</param>
    /// <param name="after">The section after the separator.</param>
    /// <param name="isFraction">Has the section a slash?</param>
    /// <returns><c>false</c> if the separator is not valid.</returns>
    private bool TryAddNumberSeparator(ReadOnlySpan<char> token, bool isAfterDigit, ReadOnlySpan<char> after, bool isFraction)
    {
        if (token[0] == _decimalSeparator)
        {
            _result.Append('.', token.Length);
            return true;
        }

        var isSpace = IsGroupSpace(token[0]);
        if (!isAfterDigit || !(isSpace || token[0] == _groupSeparator) || (isSpace && IsBeforeCurrencySymbol(after)))
        {
            AddText(token);
            return true;
        }

        // Excel does not accept a fraction with a space after the whole number.
        if (isSpace && isFraction)
            return false;

        if (!HasTextBeforeDigit(after))
            _result.Append(',', token.Length);

        return true;
    }

    /// <summary>
    /// Is the next text the currency symbol of a culture that writes a space before the symbol, e.g. in <c>0,00 €</c>? In the French
    /// formats of Excel, this space is a text. The symbol can be in brackets, e.g. in <c>0,00 [$€-40C]</c>.
    /// </summary>
    private bool IsBeforeCurrencySymbol(ReadOnlySpan<char> after)
    {
        const int numberSpaceSymbol = 3;
        var format = _culture.NumberFormat;
        if (after.StartsWith("[$"))
            after = after[2..];

        return format.CurrencyPositivePattern == numberSpaceSymbol && after.StartsWith(format.CurrencySymbol, StringComparison.Ordinal);
    }

    /// <summary>
    /// Has the rest of a section a text at its start and a digit or a decimal separator after the text?
    /// </summary>
    private bool HasTextBeforeDigit(ReadOnlySpan<char> rest)
    {
        for (int i = 0, length; i < rest.Length; i += length)
        {
            length = GetTokenLength(rest[i..]);
            if (IsDigit(rest[i]))
                return i > 0;
        }

        return false;
    }

    /// <summary>
    /// Is the character the usual space that separates groups of digits? In French, .NET has a narrow no-break space. There, Excel
    /// accepts both spaces.
    /// </summary>
    private bool IsGroupSpace(char c) => c == ' ' && _groupSeparator is ' ' or '\u202F';

    /// <summary>
    /// A part of a date that the library for number formats can't show. For the library, the letter <c>m</c> beside an hour is
    /// always the minute, and in other places it is always the month.
    /// </summary>
    /// <param name="Placeholder">The character in the format at the place of the part.</param>
    /// <param name="IsMinute">Is the part the minute? If not, it is the month.</param>
    /// <param name="Format">The English format that has the part between two characters <see cref="PartMark"/>.</param>
    internal sealed record DatePart(char Placeholder, bool IsMinute, string Format);
}
