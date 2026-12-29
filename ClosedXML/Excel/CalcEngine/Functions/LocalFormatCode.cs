using System;
using System.Collections.Frozen;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using ExcelNumberFormat;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// The format of <c>TEXT</c> as a language writes it. Excel reads the letters and the separators of the language, e.g.
/// <c>TT.MM.JJJJ</c> and <c>0,00</c> in German. This class writes the format with the English letters and separators.
/// </summary>
/// <remarks>
/// The project DnaCalc has recorded results of Excel for German, French, Turkish, Japanese and English. The letters
/// of the other languages are from the documentation of Microsoft for <c>TEXT</c>, as DnaCalc has them. The file
/// <c>THIRD-PARTY-NOTICES.md</c> has the license of DnaCalc. A check workbook has results of Excel for Finnish.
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
    /// The letters of a language and the English letters for them. A lower case letter is also for the upper case letter, if the
    /// upper case letter is not in the list. The letter <c>a</c> of the year in Spanish, French, Italian and Portuguese is not in
    /// the list, because three letters show the complete year.
    /// </summary>
    private static readonly FrozenDictionary<string, (string Local, string English)> Letters = new Dictionary<string, (string, string)>
    {
        ["cs"] = ("dmrhs", "dmyhs"),
        ["da"] = ("dmåts", "dmyhs"),
        ["de"] = ("tMmjhs", "dmNyhs"),
        ["es"] = ("dmhs", "dmhs"),
        ["fi"] = ("pkvtms", "dMyhNs"),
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

    private readonly CultureInfo _culture;
    private readonly TextFormatNames _names;
    private readonly (string Local, string English) _letters;
    private readonly char _decimalSeparator;
    private readonly char _groupSeparator;

    /// <summary>
    /// Is the slash between two parts of a date the date separator? If not, Excel writes a slash.
    /// </summary>
    private readonly bool _hasDateSlash;

    /// <summary>
    /// The meaning of <c>M</c> and <c>m</c> in the English format.
    /// </summary>
    private readonly MonthAndMinuteLetters _monthAndMinute;

    /// <summary>
    /// Is <c>A/P</c> a part of a time? Excel shows it as a text with the regions English (South Africa) and English (Switzerland). The
    /// results of the other regions are not recorded.
    /// </summary>
    private readonly bool _hasShortHalfOfDay;
    private readonly StringBuilder _result;

    private LocalFormatCode(string text, CultureInfo culture, TextFormatNames names, (string Local, string English) letters)
    {
        _culture = culture;
        _names = names;
        _letters = letters;
        (_decimalSeparator, _groupSeparator) = GetSeparators(culture);
        _hasDateSlash = !Letters.ContainsKey(culture.TwoLetterISOLanguageName) || culture.DateTimeFormat.DateSeparator == "/";
        _monthAndMinute = letters.English.Contains(Month) ? MonthAndMinuteLetters.Separate
            : letters.English.Contains(Minute) ? MonthAndMinuteLetters.LowerCaseIsMinute
            : MonthAndMinuteLetters.Same;
        _hasShortHalfOfDay = culture.Name is not ("en-ZA" or "en-CH");
        _result = new StringBuilder(text.Length + 8);
    }

    /// <summary>
    /// Write the format with the English letters and separators.
    /// </summary>
    /// <returns>
    /// The English format, and the meaning of <c>M</c> and <c>m</c> in it. It is null if Excel does not accept the format. The library
    /// for number formats does not accept the other formats that Excel refuses.
    /// </returns>
    internal static (string Text, MonthAndMinuteLetters Letters)? Read(string text, CultureInfo culture)
    {
        text = ReplaceFullWidth(text);
        var code = new LocalFormatCode(text, culture, TextFormatNames.Get(culture), GetLetters(culture));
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

        return (code._result.ToString(), code._monthAndMinute);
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
        var isDate = IsDate(section);
        var hasPart = false;
        var hasHalfOfDay = false;
        var hasFill = false;
        var hasContent = false;
        for (int i = 0, length; i < section.Length; i += length)
        {
            length = GetTokenLength(section[i..]);
            var token = section.Slice(i, length);
            var rest = section[(i + length)..];
            var isPart = IsDatePart(token);
            hasPart |= isDate && isPart;
            hasHalfOfDay |= IsHalfOfDay(token);
            hasContent |= isPart || token[0] is not ('[' or '*');
            if (IsGeneral(token))
            {
                _result.Append(TextFormatNames.English.General);
            }
            else if (token[0] == '[')
            {
                if (!TryAddBracket(token))
                    return false;
            }
            else if (token[0] == '*')
            {
                // The function does not repeat the character after * to the width of a cell.
                if (length == 1 || TextFormat.IsWide(token[1]))
                    return false;

                hasFill = true;
                EndPart();
            }
            else if (!_hasShortHalfOfDay && IsShortHalfOfDay(token))
            {
                // A slash before the first part is not valid.
                if (!hasPart)
                    return false;

                AddText(token);
            }
            else if (IsSign(token))
            {
                AddSign(token);
            }
            else if (GetLetter(token[0]) is { } letter)
            {
                AddPart(letter, length);
            }
            else if (token[0] is 'a' or 'A' && isPart && TextFormat.IsLetterAYear(_culture))
            {
                AddLetters('y', length > 2 ? 4 : length);
            }
            else if (token[0] is 'n' or 'N')
            {
                // Excel does not accept the letter n. For the library, the letters of the English name General are not single letters.
                return false;
            }
            else if (EnglishLetters.Local.Contains(char.ToLowerInvariant(token[0])) || (token[0] == '/' && hasPart && !_hasDateSlash))
            {
                AddText(token);
            }
            else if (IsSeparator(token[0]))
            {
                AddSeparator(token, rest, isDate || (hasHalfOfDay && IsGroupSpace(token[0])), hasPart);
            }
            else
            {
                _result.Append(token);

                // Only a capital E before a sign is an exponent. For the library, a small letter is one too.
                if (token[0] == 'e' && !rest.IsEmpty && rest[0] is '+' or '-')
                    EndPart();
            }
        }

        // For the library, a section with only brackets has the format General. With a fill character, it is an empty text.
        if (hasFill && !hasContent)
            _result.Append("\"\"");

        return true;
    }

    /// <summary>
    /// Add a part of a date. A longer <c>m</c> is the name of a month, and a minute has at most two digits.
    /// </summary>
    private void AddPart(char letter, int length)
    {
        const int maxMinuteLetters = 2;
        if (letter == Minute)
            AddLetters('m', Math.Min(length, maxMinuteLetters));
        else
            AddLetters(letter == 'm' && _monthAndMinute == MonthAndMinuteLetters.LowerCaseIsMinute ? Month : letter, length);
    }

    private void AddLetters(char letter, int length)
    {
        // The library reads equal letters next to each other as one part.
        if (_result.Length > 0 && char.ToLowerInvariant(_result[^1]) == char.ToLowerInvariant(letter))
            EndPart();

        _result.Append(letter, length);
    }

    /// <summary>
    /// End a part of a date or of a time with an empty text. Without it, the library reads the next letters as the same part, if the
    /// characters between them are not in the English format.
    /// </summary>
    private void EndPart()
    {
        if (_result.Length > 0 && char.IsAsciiLetter(_result[^1]))
            _result.Append("\"\"");
    }

    /// <summary>
    /// Add a part with the same meaning in each language. The library reads only one UTF-16 code unit after a sign.
    /// </summary>
    private void AddSign(ReadOnlySpan<char> token)
    {
        if (token[0] == '\\' && token.Length > 2)
            _result.Append('"').Append(token[1..]).Append('"');
        else if (token[0] == '_' && token.Length > 2)
            _result.Append("\" \"");
        else
            _result.Append(token);
    }

    /// <summary>
    /// Has the section a part of a date or of a time? <c>AM/PM</c> after a digit is a part of a number.
    /// </summary>
    private bool IsDate(ReadOnlySpan<char> section)
    {
        var hasDigit = false;
        for (int i = 0, length; i < section.Length; i += length)
        {
            length = GetTokenLength(section[i..]);
            var token = section.Slice(i, length);
            hasDigit |= token[0] is '0' or '#' or '?';
            if (IsDatePart(token) && !(hasDigit && IsHalfOfDay(token)))
                return true;
        }

        return false;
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
    /// Is the token <c>AM/PM</c> or <c>A/P</c>?
    /// </summary>
    private bool IsHalfOfDay(ReadOnlySpan<char> token) => token is TextFormat.ChineseHalfOfDay || token.Equals("AM/PM", StringComparison.OrdinalIgnoreCase) || (_hasShortHalfOfDay && IsShortHalfOfDay(token));

    private static bool IsShortHalfOfDay(ReadOnlySpan<char> token) => token.Equals("A/P", StringComparison.OrdinalIgnoreCase);

    private char? GetLetter(char local)
    {
        var index = _letters.Local.IndexOf(local);
        if (index < 0)
            index = _letters.Local.IndexOf(char.ToLowerInvariant(local));

        return index < 0 ? null : _letters.English[index];
    }

    /// <summary>
    /// Get the letter of an elapsed time, e.g. <c>[h]</c>. The English letters are valid only if the language also has them. Only
    /// the result of Excel for Finnish is recorded.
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
            _ => null,
        };
    }

    /// <summary>
    /// Add a text in brackets. The names of the colors, the letters of an elapsed time and the separator in the number of a condition
    /// depend on the language.
    /// </summary>
    /// <returns><c>false</c> for an unknown name that the library accepts, e.g. <c>[ENG]</c>. Files of other programs have such names.</returns>
    private bool TryAddBracket(ReadOnlySpan<char> token)
    {
        if (GetElapsedLetter(token) is { } letter)
        {
            _result.Append('[').Append(letter, token.Length - 2).Append(']');
        }
        else if (token.Length > 2 && token[^1] == ']' && (_names.IsColor(token[1..^1]) || TextFormatNames.English.IsColor(token[1..^1])))
        {
            // The text of a value has no color.
            _result.Append("[Red]");
        }
        else if (token.Length > 1 && token[1] is '<' or '>' or '=' && _decimalSeparator != '.')
        {
            // The number ends at the first character that has no meaning.
            const char endOfNumber = 'x';
            foreach (var c in token)
                _result.Append(c == _decimalSeparator ? '.' : c == '.' ? endOfNumber : c);
        }
        else if (token.Length > 1 && char.IsAsciiLetter(token[1]) && !token.StartsWith("[DBNum", StringComparison.OrdinalIgnoreCase))
        {
            return false;
        }
        else
        {
            _result.Append(token);
        }

        return true;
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

    /// <summary>
    /// Add a separator. The library knows if a separator is a text in a number. After a part of a date, only a decimal separator before
    /// a zero is not a text. Before the first part, a decimal separator starts a number, so the library does not accept the date.
    /// </summary>
    /// <param name="token">The separator.</param>
    /// <param name="rest">The rest of the section.</param>
    /// <param name="hasTextSeparator">Is a group separator a text? It is a text in a date, and a space is one after <c>AM/PM</c>.</param>
    /// <param name="hasPart">Is the separator after a part of a date?</param>
    private void AddSeparator(ReadOnlySpan<char> token, ReadOnlySpan<char> rest, bool hasTextSeparator, bool hasPart)
    {
        if (token[0] == _decimalSeparator && (!hasPart || _decimalSeparator == '.' || rest.StartsWith('0')))
            _result.Append('.', token.Length);
        else if (!hasTextSeparator && (IsGroupSpace(token[0]) || token[0] == _groupSeparator) && !(IsGroupSpace(token[0]) && (IsBeforeHalfOfDay(rest) || IsBeforeCurrencySymbol(rest))))
            _result.Append(',', token.Length);
        else
            AddText(token);
    }

    private bool IsBeforeHalfOfDay(ReadOnlySpan<char> after) => !after.IsEmpty && IsHalfOfDay(after[..GetTokenLength(after)]);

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
    /// Is the character the usual space that separates groups of digits? In French, .NET has a narrow no-break space. There, Excel
    /// accepts both spaces.
    /// </summary>
    private bool IsGroupSpace(char c) => c == ' ' && _groupSeparator is ' ' or '\u202F';
}
